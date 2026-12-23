#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Полностью автоматическая выгрузка «Истории вызовов» Mango Office за период.

Mango не формирует отчёт за большой период (ошибка), поэтому скрипт сам —
мышью и клавиатурой — повторяет ваши ручные действия для каждого кусочка
по 2 дня: ставит даты «с»/«по» -> «Сформировать» -> «Экспорт в CSV» ->
«Начать экспорт» -> сохраняет файл. В конце склеивает всё в один CSV на
месяц (логика — merge_csv.py).

Запуск (Windows):
    1) pip install -r requirements.txt
    2) python mango_auto_export.py --calibrate   # один раз: показать скрипту,
                                                  # где кнопки (навести мышь)
    3) python mango_auto_export.py --start 2026-07-01 --end 2026-09-30

Или просто двойной клик по run_auto_export.bat.

Предпроверка без кликов:  --dry-run (печатает план кусочков).
Только склейка уже скачанных файлов:  --merge-only

ВАЖНО:
- Mango должен быть открыт, на экране «История вызовов», окно развёрнуто.
- Пока скрипт работает — не трогать мышь и клавиатуру. Аварийный выход:
  увести мышь в угол экрана (pyautogui FAILSAFE) или Ctrl+C в консоли.
  Прерванный запуск можно повторить: готовые кусочки пропускаются.
- Один раз вручную сделайте экспорт в Mango, чтобы приложение запомнило
  настройки диалога: CSV, кодировка Windows-1251, разделитель «;»,
  формат даты ДД.ММ.ГГГГ и нужный набор полей. Скрипт эти настройки не меняет.
- Распакуйте папку скриптов в путь БЕЗ кириллицы и пробелов, например
  C:\\mango-export\\ — так надёжнее при вводе пути в диалоге сохранения.
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import re
import shutil
import sys
import time
import traceback
from datetime import date, datetime, timedelta
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
CONFIG_PATH = SCRIPT_DIR / "config.json"

DEFAULT_CONFIG = {
    # Координаты ставит --calibrate. Формат: {"x":..,"y":..,
    # "rel_x":0..1,"rel_y":0..1} — rel_* относительно окна Mango,
    # чтобы клики не сбивались при сдвиге окна.
    "date_from": None,
    "date_to": None,
    "date_from_cal": None,   # значок календаря поля «с»
    "date_to_cal": None,     # значок календаря поля «по»
    "calendar": None,        # {"cell1": {...}, "dx": px, "dy": px, "cal_w": px}
    "btn_form": None,
    "btn_export_csv": None,
    "btn_start_export": None,
    "btn_close_export": None,  # крестик окна «Экспорт» (необязательно:
    # если задан — закрывать окно после каждого кусочка)
    # Если кнопка «Начать экспорт» — кнопка по умолчанию в диалоге:
    "use_enter_for_start_export": False,
    # Как вводить дату: "digits" (05072026) надёжнее для QDateEdit Mango.
    "date_input_mode": "digits",
    "form_wait_sec": 10,        # макс. ожидание таблицы после «Сформировать»
    # (выход раньше — как только таблица перестанет перерисовываться)
    "export_dialog_wait_sec": 3,  # макс. ожидание окна «Экспорт» после клика
    # (окно открывается мгновенно — выход по факту открытия)
    "save_dialog_wait_sec": 4,    # совместимость: диалог ждём поллингом
    "between_chunks_sec": 2,    # в коде урезается до 0.5 сек (чистая пауза)
    "file_wait_timeout_sec": 180,
    "chunk_days": 2,
    "folder": "raw",            # сырые кусочки по 2 дня
    "out": "merged",            # собранные файлы по месяцам
    "merge_encoding": "cp1251",
}


# --------------------------------------------------------------------------
# Чистая логика (без GUI) — покрыта тестами
# --------------------------------------------------------------------------

def chunk_ranges(start: date, end: date, days: int):
    """Период -> список кусочков [с, по] по `days` дней включительно, без overlap."""
    if days < 1:
        raise ValueError("chunk_days должен быть >= 1")
    if end < start:
        raise ValueError("Дата окончания раньше даты начала")
    out = []
    cur = start
    while cur <= end:
        chunk_end = min(cur + timedelta(days=days - 1), end)
        out.append((cur, chunk_end))
        cur = chunk_end + timedelta(days=1)
    return out


def parse_only_days(text):
    """«2026-09-02, 2026-09-28» -> отсортированный список дат без дублей."""
    days = []
    for part in (text or "").split(","):
        part = part.strip()
        if part:
            days.append(date.fromisoformat(part))
    return sorted(set(days))


def chunks_for_period(start, end, chunk_days, only_days=None):
    """
    Как резать период на кусочки. only_days — качать только эти дни,
    каждый одним кусочком (докачка вторых дней кусочков, обрезанных
    лимитом Mango в 1000 строк, и отсутствующих кусочков).
    """
    if only_days:
        return [(d, d) for d in only_days]
    return chunk_ranges(start, end, chunk_days)


def chunk_filename(d1: date, d2: date) -> str:
    # Только ASCII: имя вводится в диалог сохранения Windows, где кириллица
    # при печати (fallback без буфера) теряется и файл не создаётся.
    return f"mango_{d1:%Y-%m-%d}_{d2:%Y-%m-%d}.csv"


def resolve_dir(value) -> Path:
    """Папка из конфига/аргумента: относительный путь — от папки скрипта."""
    p = Path(value)
    return p if p.is_absolute() else SCRIPT_DIR / p


def load_config(create=False) -> dict:
    cfg = dict(DEFAULT_CONFIG)
    if CONFIG_PATH.exists():
        try:
            cfg.update(json.loads(CONFIG_PATH.read_text(encoding="utf-8")))
        except (ValueError, OSError) as exc:
            print(f"! Не смог прочитать config.json ({exc}), беру значения по умолчанию")
    elif create:
        save_config(cfg)
    return cfg


def save_config(cfg: dict):
    CONFIG_PATH.write_text(
        json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


# --------------------------------------------------------------------------
# GUI-хелперы (pyautogui импортируется лениво: --dry-run работает без него)
# --------------------------------------------------------------------------

_gui = None


def gui():
    global _gui
    if _gui is None:
        try:
            import pyautogui
        except ImportError:
            print("Не установлен pyautogui. Выполните:\n"
                  "    pip install -r requirements.txt")
            raise SystemExit(2)
        pyautogui.FAILSAFE = True   # мышь в угол экрана = экстренный стоп
        pyautogui.PAUSE = 0.03  # было 0.1: на ~50 действий/кусочек экономия ~3 сек
        _gui = pyautogui
    return _gui


_RECT_CACHE = {"at": 0.0, "rect": None}


def window_rect():
    """Прямоугольник главного окна Mango (если доступен через pywinauto)."""
    now = time.monotonic()
    if now - _RECT_CACHE["at"] < 5:
        return _RECT_CACHE["rect"]
    rect = _window_rect_uncached()
    _RECT_CACHE.update(at=now, rect=rect)
    return rect


def _window_rect_uncached():
    try:
        from pywinauto import Desktop
        win = Desktop(backend="uia").window(title_re=".*MANGO OFFICE.*")
        rect = win.rectangle()
        if rect.width() > 0 and rect.height() > 0:
            return rect
    except Exception:
        pass
    return None


def resolve_point(cfg: dict, key: str):
    """Точка из конфига -> абсолютные (x, y) с учётом текущего окна Mango."""
    return _resolve_point_value(cfg.get(key))


def _resolve_point_value(point):
    if not point:
        return None
    if isinstance(point, (list, tuple)):
        return int(point[0]), int(point[1])
    rect = window_rect() if ("rel_x" in point and "rel_y" in point) else None
    if rect is not None:
        x = rect.left + point["rel_x"] * rect.width()
        y = rect.top + point["rel_y"] * rect.height()
        return int(x), int(y)
    return int(point["x"]), int(point["y"])


def click_point(pg, cfg, key, label):
    xy = resolve_point(cfg, key)
    if xy is None:
        raise RuntimeError(
            f"В config.json не задана точка «{label}». "
            f"Запустите сначала: python mango_auto_export.py --calibrate")
    pg.click(xy[0], xy[1])


def _clipboard_api():
    """user32/kernel32 с правильными типами указателей (c_void_p обязателен:
    без restype ctypes считает указатели 32-битными и хендлы обрезаются —
    на 64-битной Windows буфер обмена при этом молча не работает)."""
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalAlloc.argtypes = [ctypes.c_uint32, ctypes.c_size_t]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    user32.SetClipboardData.argtypes = [ctypes.c_uint, ctypes.c_void_p]
    user32.GetClipboardData.restype = ctypes.c_void_p
    user32.GetClipboardData.argtypes = [ctypes.c_uint]
    user32.OpenClipboard.restype = ctypes.c_bool
    user32.OpenClipboard.argtypes = [ctypes.c_void_p]
    return user32, kernel32


def set_clipboard_text(text: str) -> bool:
    """Положить текст в буфер обмена Windows (надёжно вводит кириллицу)."""
    try:
        user32, kernel32 = _clipboard_api()
        if not user32.OpenClipboard(None):
            return False
        try:
            user32.EmptyClipboard()
            data = (text + "\0").encode("utf-16-le")
            handle = kernel32.GlobalAlloc(0x0002, len(data))  # GMEM_MOVEABLE
            if not handle:
                return False
            locked = kernel32.GlobalLock(handle)
            if not locked:
                return False
            ctypes.memmove(locked, data, len(data))
            kernel32.GlobalUnlock(handle)
            return bool(user32.SetClipboardData(13, handle))  # CF_UNICODETEXT
        finally:
            user32.CloseClipboard()
    except Exception:
        return False


def get_clipboard_text():
    """Текст из буфера обмена Windows или None, если недоступен."""
    try:
        user32, kernel32 = _clipboard_api()
        if not user32.OpenClipboard(None):
            return None
        try:
            handle = user32.GetClipboardData(13)  # CF_UNICODETEXT
            if not handle:
                return None
            locked = kernel32.GlobalLock(handle)
            if not locked:
                return None
            try:
                return ctypes.wstring_at(locked)
            finally:
                kernel32.GlobalUnlock(handle)
        finally:
            user32.CloseClipboard()
    except Exception:
        return None


def paste_text(pg, text: str) -> bool:
    """
    Вставить текст из буфера обмена, проверив чтение обратно.
    True — вставка подтверждена буфером; False — не удалось, текст напечатан
    с клавиатуры (кириллица при этом может потеряться: имена файлов ASCII).
    """
    for _ in range(3):
        if set_clipboard_text(text) and get_clipboard_text() == text:
            pg.hotkey("ctrl", "v")
            return True
        time.sleep(0.2)
    pg.write(text, interval=0.02)
    return False


def save_debug_screenshot(pg):
    """Полный снимок экрана в папку debug (диагностика диалога сохранения)."""
    try:
        outdir = SCRIPT_DIR / "debug"
        outdir.mkdir(exist_ok=True)
        path = outdir / f"save_dialog_{time.strftime('%H%M%S')}.png"
        try:
            from PIL import ImageGrab
            ImageGrab.grab(all_screens=True).save(path)
        except Exception:
            pg.screenshot().save(path)
        print(f"    снимок экрана для проверки: {path}")
        return path
    except Exception:
        return None


def _console_hwnd():
    try:
        return ctypes.windll.kernel32.GetConsoleWindow()
    except Exception:
        return None


def minimize_console():
    """Свернуть окно консоли: оно иначе перекрывает диалоги Mango."""
    hwnd = _console_hwnd()
    if hwnd:
        try:
            ctypes.windll.user32.ShowWindow(hwnd, 6)  # SW_MINIMIZE
            return True
        except Exception:
            pass
    return False


def restore_console():
    hwnd = _console_hwnd()
    if hwnd:
        try:
            ctypes.windll.user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            ctypes.windll.user32.SetForegroundWindow(hwnd)
        except Exception:
            pass


def countdown_capture(pg, label: str, seconds: int = 3):
    """Тикающие секунды, пока пользователь наводит мышь на нужное место."""
    print(f"\n>>> Наведите мышь на: {label}")
    for i in range(seconds, 0, -1):
        print(f"    {i}…", end="\r", flush=True)
        time.sleep(1)
    pos = pg.position()
    print(f"    запомнил: x={pos.x}, y={pos.y}          ")
    return pos


def make_point(pos, rect=None):
    point = {"x": int(pos.x), "y": int(pos.y)}
    if rect is not None:
        point["rel_x"] = round((pos.x - rect.left) / rect.width(), 5)
        point["rel_y"] = round((pos.y - rect.top) / rect.height(), 5)
    return point


def calibrate(cfg: dict):
    pg = gui()
    print("КАЛИБРОВКА. Откройте Mango на экране «История вызовов», "
          "окно — как обычно (лучше развёрнуто).")
    print("Для каждой позиции у вас будет 3 секунды навести мышь.")
    # Для полей дат снимаем ДВЕ точки: левый край (первые цифры «ДД») и
    # правый край (последние цифры года, перед значком календаря). По ним
    # скрипт сам вычисляет центры секций дня/месяца/года и кликает каждую
    # секцию отдельно — не зависит от того, какая секция «активна» в поле.
    for key, label in (("date_from", "даты «С»"), ("date_to", "даты «ПО»")):
        pos_l = countdown_capture(
            pg, f"поле {label}: ЛЕВЫЙ край — на первые цифры дня «ДД» "
                f"(НЕ на значок календаря!)")
        pos_r = countdown_capture(
            pg, f"поле {label}: ПРАВЫЙ край — на последние цифры года "
                f"(перед значком календаря)")
        point = make_point(pos_l, window_rect())
        point["x_right"] = int(pos_r.x)
        rect = window_rect()
        if rect is not None:
            point["rel_x_right"] = round((pos_r.x - rect.left) / rect.width(), 5)
        cfg[key] = point
    for key, label in (("date_from_cal", "даты «С»"), ("date_to_cal", "даты «ПО»")):
        pos = countdown_capture(
            pg, f"значок КАЛЕНДАРЯ поля {label} (справа от поля даты)")
        cfg[key] = make_point(pos, window_rect())
    steps = [
        ("btn_form", "оранжевая кнопка «Сформировать»"),
        ("btn_export_csv", "кнопка «Экспорт в CSV» внизу слева"),
    ]
    for key, label in steps:
        pos = countdown_capture(pg, label)
        cfg[key] = make_point(pos, window_rect())

    print("\n>>> Теперь вручную откройте КАЛЕНДАРЬ поля «ПО»: нажмите его "
          "значок, стрелками < > дойдите до ИЮЛЯ 2026 года. Календарь "
          "оставьте открытым, по числам НЕ кликайте! У вас 15 секунд.")
    for i in range(15, 0, -1):
        print(f"    {i}…", end="\r", flush=True)
        time.sleep(1)
    pos1 = countdown_capture(pg, "число «1» в календаре (июль 2026 года)")
    pos2 = countdown_capture(pg, "число «2» в календаре (справа от «1»)")
    pos8 = countdown_capture(pg, "число «8» в календаре (строго под «1»)")
    rect = window_rect()
    cfg["calendar"] = {
        "cell1": make_point(pos1, rect),          # ячейка «1» июля 2026 (ср, ряд 0)
        "dx": int(pos2.x - pos1.x),               # шаг колонок, px
        "dy": int(pos8.y - pos1.y),               # шаг строк, px
        "cal_w": int(rect.width()) if rect is not None else None,
    }
    pg.press("esc")  # закрыть календарь

    print("\n>>> Теперь вручную нажмите «Экспорт в CSV» внизу — откроется "
          "диалог экспорта. У вас 10 секунд.")
    for i in range(10, 0, -1):
        print(f"    {i}…", end="\r", flush=True)
        time.sleep(1)
    pos = countdown_capture(pg, "кнопку «Начать экспорт» в диалоге")
    cfg["btn_start_export"] = make_point(pos, window_rect())
    pos = countdown_capture(pg, "КРЕСТИК (✕) в заголовке этого же диалога "
                                "«Экспорт» — самая правая кнопка окна")
    cfg["btn_close_export"] = make_point(pos, window_rect())
    pg.press("esc")  # закрыть диалог экспорта, ничего не выгружая

    save_config(cfg)
    print(f"\nГотово, сохранено в {CONFIG_PATH}")
    print("Теперь запуск: python mango_auto_export.py "
          "--start 2026-07-01 --end 2026-09-30")
    return 0


def _digits_only(text) -> str:
    return "".join(ch for ch in str(text or "") if ch.isdigit())


def _read_field_text(pg, x, y):
    """Best-effort перечитать поле даты через Ctrl+A/Ctrl+C (может не сработать)."""
    set_clipboard_text("")  # Ctrl+C поле может проигнорировать — не верить старому
    pg.click(x, y)
    time.sleep(0.25)
    pg.hotkey("ctrl", "a")
    pg.hotkey("ctrl", "c")
    time.sleep(0.1)
    return get_clipboard_text()


DATE_TEXT_RE = re.compile(r"(\d{2})\.(\d{2})\.(\d{4})")


def _parse_field_date(text):
    """«03.07.2026» из текста поля -> date; None, если даты там нет."""
    m = DATE_TEXT_RE.search(str(text or ""))
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def _foreground_hwnd():
    try:
        return ctypes.windll.user32.GetForegroundWindow()
    except Exception:
        return None


def _window_title(hwnd):
    if not hwnd:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(512)
        ctypes.windll.user32.GetWindowTextW(hwnd, buf, 512)
        return buf.value
    except Exception:
        return ""


def _ensure_mango_foreground(pg=None, tries: int = 3) -> bool:
    """
    Добиться, чтобы Mango было передним окном (повторы с паузами).
    Без этого клавиатура уходит в другое окно (Проводник/консоль),
    а цифры теряются — было 23.12.2026: «по» не ставилась вообще /
    первая цифра съедалась переходом фокуса (02.09 -> 20.09).
    """
    for _ in range(tries):
        if activate_mango_window(pg):
            return True
        time.sleep(0.3)
    return activate_mango_window(pg)


def activate_mango_window(pg=None) -> bool:
    """
    Восстановить (если свёрнуто) и активировать окно Mango.
    Был случай: проверка читала поля через UIA, но клики/клавиатура
    до Mango не доходили (окно не в фокусе/перекрыто) — ввод молча
    терялся. Здесь: IsIconic -> SW_RESTORE, SetForegroundWindow,
    а если не помогло — клик по заголовку окна.
    """
    win = _uia_mango_main_window()
    if win is None:
        return False
    try:
        hwnd = win.handle
        user32 = ctypes.windll.user32
        if user32.IsIconic(hwnd):
            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            time.sleep(0.4)
        if _foreground_hwnd() != hwnd:
            user32.SetForegroundWindow(hwnd)
            user32.BringWindowToTop(hwnd)
            time.sleep(0.2)
        if pg is not None and _foreground_hwnd() != hwnd:
            rect = win.rectangle()
            pg.click((rect.left + rect.right) // 2, rect.top + 8)
            time.sleep(0.25)
        return _foreground_hwnd() == hwnd
    except Exception:
        return False


def _uia_mango_main_window():
    """Главное окно Mango через UIA (самое большое с MANGO OFFICE в заголовке)."""
    windows = _uia_windows()
    if not windows:
        return None
    best, best_area = None, -1
    for win in windows:
        try:
            if "MANGO OFFICE" not in (win.window_text() or ""):
                continue
            rect = win.rectangle()
            area = rect.width() * rect.height()
        except Exception:
            continue
        if area > best_area:
            best, best_area = win, area
    return best


def _uia_elements_by_type(win, types):
    """Потомки окна заданных UIA-типов (Spinner у Qt — поле даты целиком!)."""
    try:
        return list(win.descendants(control_type=types))
    except Exception:
        pass
    result = []
    try:
        for el in win.descendants():
            try:
                if el.element_info.control_type in types:
                    result.append(el)
            except Exception:
                continue
    except Exception:
        return []
    return result


def _uia_date_edit_at(x, y):
    """
    (element, дата) поля даты Mango, накрывающего точку (x, y).
    (None, None) — UIA поле не видит целиком (pywinauto нет / другое окно).
    Поле даты Qt отдаёт как Spinner (текст — дата целиком), не как Edit:
    искать только Edit — промахнуться мимо настоящих полей (это и было).
    """
    win = _uia_mango_main_window()
    if win is None:
        return None, None
    edits = _uia_elements_by_type(win, ("Edit", "Spinner"))
    fallback = None  # наименьший накрывающий контрол без даты (секция-спинбокс)
    for el in edits:
        try:
            rect = el.rectangle()
            if not (rect.left <= x <= rect.right
                    and rect.top <= y <= rect.bottom):
                continue
            area = rect.width() * rect.height()
            parsed = _parse_field_date(el.window_text())
        except Exception:
            continue
        if parsed is not None:
            return el, parsed
        if fallback is None or area < fallback[0]:
            fallback = (area, el)
    if fallback is not None:
        return fallback[1], None
    return None, None


def read_date_via_uia(cfg, key):
    """Дата из поля через UIA, или None (недоступно/поле не видно целиком)."""
    xy = resolve_point(cfg, key)
    if xy is None:
        return None
    _el, parsed = _uia_date_edit_at(xy[0], xy[1])
    return parsed


def try_set_date_via_uia(cfg, key, d) -> bool:
    """
    Задать дату напрямую в UIA-поле и перечитать: True только если в поле
    легло ровно d. Видит поле целиком — ставим; не видит — не трогаем
    (вызывающий код уйдёт в клики по секциям/календарю).
    """
    xy = resolve_point(cfg, key)
    if xy is None:
        return False
    el, parsed = _uia_date_edit_at(xy[0], xy[1])
    if el is None or parsed is None:
        return False
    text = d.strftime("%d.%m.%Y")
    try:
        el.set_focus()
    except Exception:
        pass
    done = False
    try:
        el.set_edit_text(text)
        done = (el.window_text() or "").strip() == text
    except Exception:
        done = False
    if not done:
        # Qt-пир может молча игнорировать SetValue — печатаем в элемент.
        # Одиночный клик ввод не открывает: нужен двойной, цифры без точек.
        try:
            el.double_click_input()
        except Exception:
            try:
                el.click_input()
                el.click_input()
            except Exception:
                pass
        try:
            el.type_keys("^a")
            el.type_keys(d.strftime("%d%m%Y"))
        except Exception:
            return False
    try:
        el.type_keys("{Tab}")  # зафиксировать значение секции/поля
    except Exception:
        pass
    return read_date_via_uia(cfg, key) == d


def _assemble_section_date(texts):
    """['03','07','2026'] (день, месяц, год по порядку) -> date; иначе None."""
    if len(texts) < 3:
        return None
    try:
        return date(int(texts[2]), int(texts[1]), int(texts[0]))
    except (ValueError, TypeError):
        return None


def _uia_section_elements(cfg, key):
    """
    [(текст, элемент), ...] числовых секций поля даты, отсортированных по x.
    Qt-виджет даты может отдавать в UIA не поле целиком, а три спинбокса
    секций («03», «07», «2026») — их и ищем в окрестности калиброванного поля.
    """
    xy = resolve_point(cfg, key)
    if xy is None:
        return []
    win = _uia_mango_main_window()
    if win is None:
        return []
    try:
        lx, _ly = section_point(cfg, key, 0.0)
        rx, _ry = section_point(cfg, key, 1.0)
    except Exception:
        return []
    x1, x2 = min(lx, rx) - 6, max(lx, rx) + 6
    y1, y2 = xy[1] - 16, xy[1] + 16
    found = []
    try:
        elements = win.descendants()
    except Exception:
        return []
    for el in elements:
        try:
            rect = el.rectangle()
            cx = (rect.left + rect.right) // 2
            cy = (rect.top + rect.bottom) // 2
            if not (x1 <= cx <= x2 and y1 <= cy <= y2):
                continue
            txt = (el.window_text() or "").strip()
        except Exception:
            continue
        if re.fullmatch(r"\d{1,4}", txt):
            found.append((cx, txt, el))
    found.sort(key=lambda t: t[0])
    result, seen = [], set()
    for cx, txt, el in found:
        if (cx, txt) in seen:
            continue
        seen.add((cx, txt))
        result.append((txt, el))
    return result


def read_date_via_uia_sections(cfg, key):
    """Дата, собранная из UIA-секций поля (день/месяц/год), или None."""
    texts = [t for t, _el in _uia_section_elements(cfg, key)]
    return _assemble_section_date(texts)


def try_set_date_via_uia_sections(cfg, key, d) -> bool:
    """
    Задать дату по секциям через UIA-спинбоксы и перечитать секции обратно.
    True только если все три секции легли верно. Секции не нашлись или
    не собираются в дату — не трогаем (уйдёт в клики/клавиатуру).
    """
    elements = _uia_section_elements(cfg, key)
    if len(elements) < 3:
        return False
    if _assemble_section_date([t for t, _el in elements]) is None:
        return False
    parts = (d.strftime("%d"), d.strftime("%m"), d.strftime("%Y"))
    for (_txt, el), part in zip(elements[:3], parts):
        try:
            el.set_focus()
        except Exception:
            pass
        done = False
        try:
            el.set_edit_text(part)
            done = (el.window_text() or "").strip() == part
        except Exception:
            done = False
        if not done:
            try:
                el.double_click_input()
            except Exception:
                try:
                    el.click_input()
                    el.click_input()
                except Exception:
                    pass
            try:
                el.type_keys("^a")
                el.type_keys(part)
            except Exception:
                return False
    try:
        elements[2][1].type_keys("{Tab}")
    except Exception:
        pass
    return read_date_via_uia_sections(cfg, key) == d


def _window_image():
    """(PIL-снимок главного окна Mango, его rect) или (None, None).
    Снимок через UIA окна: region-снимок pyautogui на левом мониторе
    (минусовые координаты) даёт чёрный кадр."""
    win = _uia_mango_main_window()
    if win is None:
        return None, None
    try:
        return win.capture_as_image(), win.rectangle()
    except Exception:
        return None, None


def _field_crop(pg, cfg, key):
    """Снимок текстовой области поля даты (None — снимок недоступен)."""
    try:
        xy = resolve_point(cfg, key)
        if xy is None:
            return None
        lx, _ly = section_point(cfg, key, 0.0)
        rx, _ry = section_point(cfg, key, 1.0)
        x1 = min(lx, rx) - 4
        x2 = max(lx, rx) + 4
        img, rect = _window_image()
        if img is not None and rect is not None:
            return img.crop((x1 - rect.left, xy[1] - rect.top - 13,
                             x2 - rect.left, xy[1] - rect.top + 13))
        return pg.screenshot(region=(max(0, x1), xy[1] - 13, x2 - x1, 26))
    except Exception:
        return None


def _crop_diff_mean(a, b):
    """Среднее отличие снимков по каналам; None — сравнить не вышло."""
    if a is None or b is None:
        return None
    try:
        ba, bb = a.tobytes(), b.tobytes()
    except Exception:
        return None
    if len(ba) != len(bb):
        return float("inf")
    if not ba:
        return 0.0
    return sum(abs(x - y) for x, y in zip(ba, bb)) / len(ba)


def read_date_field(pg, cfg, key):
    """Best-effort чтение поля даты: UIA-поле -> UIA-секции -> буфер. None — не вышло."""
    parsed = read_date_via_uia(cfg, key)
    if parsed is not None:
        return parsed
    parsed = read_date_via_uia_sections(cfg, key)
    if parsed is not None:
        return parsed
    xy = resolve_point(cfg, key)
    if xy is None or not hasattr(ctypes, "windll"):
        return None
    return _parse_field_date(_read_field_text(pg, xy[0], xy[1]))


def section_point(cfg: dict, key: str, frac: float):
    """
    Точка внутри поля даты по доле frac между левым и правым краями поля
    (точки из калибровки: x/x_right или rel_x/rel_x_right). Секции поля
    «ДД.ММ.ГГГГ» примерно: день frac~0.10, месяц ~0.35, год ~0.65.
    """
    point = cfg.get(key)
    if isinstance(point, (list, tuple)):
        return int(point[0]), int(point[1])
    rect = None
    if point and "rel_x" in point and "rel_y" in point:
        rect = window_rect()
    if rect is not None:
        left = rect.left + point["rel_x"] * rect.width()
        right = rect.left + point.get("rel_x_right", point["rel_x"]) * rect.width()
        y = rect.top + point["rel_y"] * rect.height()
    else:
        left = point["x"]
        right = point.get("x_right", point["x"])
        y = point["y"]
    return int(left + (right - left) * frac), int(y)


def _has_two_edges(cfg: dict, key: str) -> bool:
    point = cfg.get(key)
    return isinstance(point, dict) and ("x_right" in point or "rel_x_right" in point)


def _calendar_origin(cfg: dict, field_key: str):
    """
    (x1, y1, dx, dy) сетки календаря для поля field_key.
    Геометрия снята с календаря поля «по» (июль 2026); календарь поля «с»
    открывается левее ровно на разницу кнопок календарей полей.
    """
    cal = cfg.get("calendar") or {}
    cell1 = _resolve_point_value(cal.get("cell1"))
    if cell1 is None:
        return None
    dx = float(cal.get("dx") or 40)
    dy = float(cal.get("dy") or 40)
    scale = 1.0
    if cal.get("cal_w"):
        rect = window_rect()
        if rect is not None:
            scale = rect.width() / float(cal["cal_w"])
    btn_ref = resolve_point(cfg, "date_to_cal")
    btn_field = resolve_point(cfg, field_key + "_cal")
    shift_x = (btn_field[0] - btn_ref[0]) if (btn_ref and btn_field) else 0
    return cell1[0] + shift_x, cell1[1], dx * scale, dy * scale


def calendar_cell_point(cfg: dict, field_key: str, d: date):
    """Центр ячейки числа d в календаре поля field_key (любой месяц/год)."""
    origin = _calendar_origin(cfg, field_key)
    if origin is None:
        return None
    x1, y1, dx, dy = origin
    # Опорная точка: «1» июля 2026 — среда (weekday=2, ряд 0) в сетке с понедельника.
    offset = date(d.year, d.month, 1).weekday() + d.day - 1
    col, row = offset % 7, offset // 7
    return int(round(x1 + (col - 2) * dx)), int(round(y1 + row * dy))


def popup_looks_open(pg, cfg: dict, field_key: str) -> bool:
    """Оранжевый заголовок календаря ещё на экране? (пиксель над сеткой)"""
    try:
        origin = _calendar_origin(cfg, field_key)
        if origin is None:
            return False
        x1, y1, dx, dy = origin
        hx, hy = int(x1 + 2 * dx), int(y1 - 1.0 * dy)
        px = pg.screenshot(region=(hx, hy, 1, 1)).getpixel((0, 0))
        return px[0] > 180 and 70 < px[1] < 190 and px[2] < 110
    except Exception:
        return False


def _cell_shift(cfg, key, target, actual):
    """
    Вектор поправки клика по календарю: predicted(target) - predicted(actual).
    None — месяцы разные (нужна навигация стрелками, не сдвиг по сетке).
    """
    if (actual.year, actual.month) != (target.year, target.month):
        return None
    t = calendar_cell_point(cfg, key, target)
    a = calendar_cell_point(cfg, key, actual)
    if t is None or a is None:
        return None
    return t[0] - a[0], t[1] - a[1]


def fill_date(pg, cfg, key, label, d: date):
    """
    Поставить дату в поле Mango и ПРОВЕРИТЬ результат. Чек-лист способов
    (по порядку), каждый проверяется перечиткой поля (UIA-поле ->
    UIA-секции -> буфер обмена):
      0) UIA напрямую в поле целиком;
      1) UIA по трём спинбоксам секций;
      2) ДВОЙНОЙ клик в секцию дня + цифры ДДММГГГГ подряд (проверено:
         одиночный клик этот виджет в режим ввода не переводит);
      3) календарь замкнутым циклом (клик -> чтение -> сдвиг -> повтор);
      4) клики по трём секциям / клавиатура одним кликом (запасные).
    Прочиталось верно — готово. Прочиталось НЕверное значение (бывало
    20.07 вместо 04.07) — способ бракуется, пробуем следующий; если
    все дали неверное — падаем ДО «Сформировать». Поле не читается
    ни одним каналом — проверка стабильностью: тот же ввод повторно
    должен дать тот же снимок поля; стабильно — принимаем, нестабильно —
    следующий способ. Снимок тоже недоступен — старое поведение:
    продолжаем, период в конце проверит validate_chunk_file().
    """
    xy = resolve_point(cfg, key)
    if xy is None:
        raise RuntimeError(
            f"В config.json не задана точка «{label}». "
            f"Запустите сначала: python mango_auto_export.py --calibrate")
    expected_digits = d.strftime("%d%m%Y")
    expected_text = d.strftime("%d.%m.%Y")

    def fmt(actual):
        return f"{actual:%d.%m.%Y}" if actual else "не читается"

    def type_by_sections():
        for frac, digits in ((0.10, d.strftime("%d")),
                             (0.35, d.strftime("%m")),
                             (0.65, d.strftime("%Y"))):
            sx, sy = section_point(cfg, key, frac)
            pg.click(sx, sy)
            time.sleep(0.25)
            pg.write(digits, interval=0.05)
            time.sleep(0.1)
        pg.press("tab")
        time.sleep(0.3)

    def type_by_doubleclick():
        # ЭКСПЕРИМЕНТАЛЬНО ПОДТВЕРЖДЕНО на машине пользователя: одиночный
        # клик + печать виджет игнорирует (focused=True, значение не меняется),
        # а ДВОЙНОЙ клик переводит его в ввод и цифры ДДММГГГГ ложатся точно.
        if _has_two_edges(cfg, key):
            sx, sy = section_point(cfg, key, 0.10)
        else:
            sx, sy = xy
        dbl = getattr(pg, "doubleClick", None) or getattr(pg, "double_click", None)
        if dbl is not None:
            dbl(sx, sy)
        else:
            pg.click(sx, sy)
            pg.click(sx, sy)
        time.sleep(0.45)
        pg.write(d.strftime("%d%m%Y"), interval=0.09)
        time.sleep(0.2)
        pg.press("tab")
        time.sleep(0.3)

    def type_by_keyboard():
        # Один клик в секцию дня (frac 0.10 надёжно внутри «ДД»), затем
        # все цифры подряд: виджет сам продвигает секции день->месяц->год.
        if _has_two_edges(cfg, key):
            sx, sy = section_point(cfg, key, 0.10)
        else:
            sx, sy = xy
        pg.click(sx, sy)
        time.sleep(0.3)
        pg.write(d.strftime("%d%m%Y"), interval=0.09)
        time.sleep(0.2)
        pg.press("tab")
        time.sleep(0.3)

    def type_all_at_once(mode):
        pg.click(xy[0], xy[1])
        time.sleep(0.3)
        pg.hotkey("ctrl", "a")
        if mode == "paste":
            paste_text(pg, expected_text)
        else:
            pg.write(expected_digits, interval=0.04)
        pg.press("tab")
        time.sleep(0.3)

    def verify_known():
        """(True/False/None, фактическая дата): совпало / иное / не прочиталось."""
        actual = read_date_field(pg, cfg, key)
        if actual is None:
            return None, None
        return actual == d, actual

    def fail_wrong(actual):
        raise RuntimeError(
            f"Дата «{label}» не ставится: нужно {expected_text}, "
            f"а в поле — {fmt(actual)}. «Сформировать» не нажимаю, "
            f"чтобы не выгрузить чужой период. Запустите самопроверку: "
            f"python mango_auto_export.py --probe-date (она покажет, каким "
            f"способом поле вашей машины ставится и читается) и пришлите "
            f"её лог. Готовые кусочки при повторном запуске пропустятся сами.")

    def set_via_calendar():
        # Попап открывается кликом по значку календаря. Детект «открыт ли»
        # по пикселю на левом мониторе не работает (снимки региона чёрные),
        # из-за чего значок кликался дважды (открыть->закрыть) и дата не
        # выбиралась. Поэтому состояние держим сами, детерминированно:
        # Esc (гарантированно закрыто) -> ОДИН клик по значку (открыто) ->
        # стрелки месяцев в шапке -> клик по ячейке. Цикл замкнут на чтение
        # поля: не та дата — сдвиг клика на разницу клеток и повтор.
        bx, by = resolve_point(cfg, key + "_cal")
        origin = _calendar_origin(cfg, key)
        if origin is None:
            return
        x1, y1, dx, dy = origin
        adj = (0, 0)
        for _attempt in range(3):
            _r, shown = verify_known()  # какой месяц покажет попап
            pg.press("esc")
            time.sleep(0.25)
            pg.click(bx, by)
            time.sleep(0.8)
            if shown is not None:
                steps = (d.year - shown.year) * 12 + (d.month - shown.month)
                if steps:
                    arrow_x = int(x1 + (3.8 * dx if steps > 0 else -1.8 * dx))
                    arrow_y = int(y1 - 1.15 * dy)
                    for _ in range(abs(steps)):
                        pg.click(arrow_x, arrow_y)
                        time.sleep(0.35)
            cell = calendar_cell_point(cfg, key, d)
            if cell is None:
                break
            pg.click(cell[0] + adj[0], cell[1] + adj[1])
            time.sleep(0.5)
            result, actual = verify_known()
            if result is not False:
                break  # True — готово; None — не читается, дальше проверит файл
            shift = _cell_shift(cfg, key, d, actual)
            if shift is not None:
                adj = (adj[0] + shift[0], adj[1] + shift[1])
            else:
                adj = (0, 0)  # месяц не тот — следующий круг со стрелками
        pg.press("esc")
        time.sleep(0.25)

    def apply(setter):
        _ensure_mango_foreground(pg)
        pg.press("esc")  # закрыть любой висячий календарь прошлого поля
        time.sleep(0.35)
        setter()

    # Цепочка способов: (имя, функция, самопроверяющийся ли UIA-путь)
    setters = [
        ("UIA-поле", lambda: try_set_date_via_uia(cfg, key, d), True),
        ("UIA-секции", lambda: try_set_date_via_uia_sections(cfg, key, d), True),
    ]
    setters.append(("двойной клик+печать", type_by_doubleclick, False))
    if cfg.get(key + "_cal") and cfg.get("calendar"):
        setters.append(("календарь", set_via_calendar, False))
    if _has_two_edges(cfg, key):
        setters.append(("секции", type_by_sections, False))
        setters.append(("клавиатура", type_by_keyboard, False))
    else:
        setters.append(("ввод целиком", lambda: type_all_at_once("digits"), False))
        setters.append(("вставка целиком", lambda: type_all_at_once("paste"), False))

    _pre_result, _pre_actual = verify_known()
    if _pre_result is True:
        print(f"    дата «{label}»: {expected_text} (поле уже равно нужному)")
        return
    last_actual = None
    for name, setter, self_verifying in setters:
        if self_verifying:
            if setter():
                print(f"    дата «{label}»: {expected_text} "
                      f"(способ «{name}»: задана и проверена)")
                return
            continue
        result, actual = None, None
        for _try in range(3 if name == "двойной клик+печать" else 2):
            apply(setter)
            result, actual = verify_known()
            if result is not False:
                break
            if _try == 0:
                # Гонка фокуса съела цифру и т.п. — повтор того же способа.
                print(f"    дата «{label}»: способ «{name}» дал {fmt(actual)} "
                      f"вместо {expected_text} — повторяю тот же способ")
        if result is True:
            print(f"    дата «{label}»: {expected_text} "
                  f"(способ «{name}»: поле перечиталось верно)")
            return
        if result is False:
            last_actual = actual
            print(f"    дата «{label}»: способ «{name}» дал {fmt(actual)} "
                  f"вместо {expected_text} — следующий способ")
            continue
        # Поле не читается: стабильность повторного ввода по снимку поля.
        crop_a = _field_crop(pg, cfg, key)
        if crop_a is None:
            print(f"    дата «{label}»: {expected_text} (способ «{name}»; "
                  f"поле не перечиталось — период проверит файл)")
            return
        apply(setter)
        result2, actual2 = verify_known()
        if result2 is True:
            print(f"    дата «{label}»: {expected_text} "
                  f"(способ «{name}»: поле перечиталось верно)")
            return
        if result2 is False:
            last_actual = actual2
            print(f"    дата «{label}»: способ «{name}» дал {fmt(actual2)} "
                  f"вместо {expected_text} — следующий способ")
            continue
        crop_b = _field_crop(pg, cfg, key)
        diff = _crop_diff_mean(crop_a, crop_b)
        if diff is not None and diff < 3.0:
            print(f"    дата «{label}»: {expected_text} (способ «{name}»; "
                  f"поле не читается, но повторный ввод дал тот же снимок)")
            return
        print(f"    дата «{label}»: способ «{name}» нестабилен "
              f"(повторный ввод изменил поле) — следующий способ")
    if last_actual is not None:
        fail_wrong(last_actual)
    raise RuntimeError(
        f"Дату «{label}» ({expected_text}) не удалось ни задать, ни проверить: "
        "поле не читается ни через UIA, ни через буфер, а повторный ввод "
        "даёт разный результат. «Сформировать» не нажимаю. Запустите "
        "самопроверку: python mango_auto_export.py --probe-date — и пришлите "
        "её лог. Готовые кусочки при повторном запуске пропустятся сами.")


def probe_date(cfg):
    """
    Полная самопроверка полей дат за ОДИН проход (режим --probe-date):
    все варианты ввода по очереди, чтение — только через UIA без кликов.
    Варианты: set_edit_text в трёх форматах; двойной клик+печать;
    печать+Enter; pywinauto send_keys; календарь: дамп UIA попапа,
    клик по UIA-ячейке, клик по её координатам, стрелка месяца.
    Ничего не выгружает, «Сформировать» не нажимает.
    Снимки полей — в debug\\probe_*.png.
    """
    if resolve_point(cfg, "date_from") is None \
            or resolve_point(cfg, "date_to") is None:
        print("Сначала калибровка полей дат (calibrate.bat), потом --probe-date.")
        return 2
    pg = gui()
    print("ПОЛНАЯ ПРОВЕРКА ПОЛЕЙ ДАТ — все варианты за один проход. "
          "Mango открыт на «Истории вызовов», окно развёрнуто и НЕ "
          "перекрыто. Не трогайте мышь и клавиатуру 2-3 минуты.")
    print("Цели: «с» -> 03.07.2026, «по» -> 04.07.2026. После каждого "
          "варианта поле перечитывается через UIA.")
    try:
        import pywinauto
        print(f"pywinauto: установлен "
              f"(версия {getattr(pywinauto, '__version__', '?')})")
    except Exception as exc:
        print(f"pywinauto: НЕ установлен ({exc}). Выполните в папке скрипта:")
        print("    pip install -r requirements.txt")
    time.sleep(2)
    minimized = minimize_console()
    print(f"Активация окна Mango: {activate_mango_window(pg)} | "
          f"foreground сейчас: {_window_title(_foreground_hwnd())!r}")
    debug_dir = SCRIPT_DIR / "debug"
    debug_dir.mkdir(exist_ok=True)

    def save_crop(key, tag):
        img = _field_crop(pg, cfg, key)
        if img is not None:
            try:
                img.save(debug_dir / f"probe_{key}_{tag}.png")
            except Exception:
                pass

    try:
        win = _uia_mango_main_window()
        print(f"\nUIA главное окно Mango: "
              f"{win.window_text() if win else None}")
        for key, label, target in (("date_from", "с", date(2026, 7, 3)),
                                   ("date_to", "по", date(2026, 7, 4))):
            xy = resolve_point(cfg, key)
            bx, by = resolve_point(cfg, key + "_cal")
            print(f"\n=== поле «{label}» -> цель {target:%d.%m.%Y} ===")
            works = []

            def uread(tag):
                elx, val = _uia_date_edit_at(xy[0], xy[1])
                foc = "?"
                try:
                    foc = elx.has_keyboard_focus() if elx is not None else "?"
                except Exception:
                    foc = "?"
                print(f"    [{tag}] UIA-поле: {val} | focused={foc} | "
                      f"foreground: {_window_title(_foreground_hwnd())!r}")
                return val

            def variant(tag, fn):
                print(f"  -- вариант: {tag}")
                try:
                    activate_mango_window(pg)
                    pg.press("esc")
                    time.sleep(0.15)
                    fn()
                    time.sleep(0.4)
                except Exception as exc:
                    print(f"    вариант упал: {exc!r}")
                    return False
                ok = uread(tag) == target
                print(f"    вариант {tag}: {'РАБОТАЕТ' if ok else 'нет'}")
                if ok:
                    works.append(tag)
                return ok

            def el_now():
                elx, _v = _uia_date_edit_at(xy[0], xy[1])
                return elx

            uread("старт")
            save_crop(key, "before")

            # Варианты записи через UIA в разных форматах.
            for fmt_name, fmt in (("set_edit_text ДД.ММ.ГГГГ", "%d.%m.%Y"),
                                  ("set_edit_text цифры", "%d%m%Y"),
                                  ("set_edit_text ISO", "%Y-%m-%d")):
                def do_set(fmt=fmt):
                    elx = el_now()
                    if elx is not None:
                        elx.set_edit_text(target.strftime(fmt))
                variant(fmt_name, do_set)

            # Двойной клик по секции дня + печать.
            def do_dblclick():
                sx, sy = section_point(cfg, key, 0.10)
                try:
                    pg.doubleClick(sx, sy)
                except Exception:
                    pg.click(sx, sy)
                    pg.click(sx, sy)
                time.sleep(0.3)
                pg.write(target.strftime("%d%m%Y"), interval=0.09)
                pg.press("tab")
            variant("двойной клик+печать", do_dblclick)

            # Печать + Enter вместо Tab.
            def do_enter():
                sx, sy = section_point(cfg, key, 0.10)
                pg.click(sx, sy)
                time.sleep(0.3)
                pg.write(target.strftime("%d%m%Y"), interval=0.09)
                pg.press("enter")
            variant("печать+Enter", do_enter)

            # pywinauto send_keys после UIA-клика по элементу.
            def do_sendkeys():
                elx = el_now()
                if elx is not None:
                    elx.click_input()
                time.sleep(0.3)
                from pywinauto.keyboard import send_keys
                send_keys(target.strftime("%d%m%Y"))
                pg.press("tab")
            variant("UIA-клик+send_keys", do_sendkeys)

            # Календарь: открыть, дамп попапа, клики по ячейке.
            def popup_elements():
                lx, _ly = section_point(cfg, key, 0.0)
                x1, x2 = lx - 80, lx + 480
                y1, y2 = xy[1] - 10, xy[1] + 430
                found = []
                for w in (_uia_windows() or []):
                    try:
                        wr = w.rectangle()
                    except Exception:
                        continue
                    if wr.right < x1 or wr.left > x2 \
                            or wr.bottom < y1 or wr.top > y2:
                        continue
                    try:
                        els = w.descendants()
                    except Exception:
                        continue
                    for el in els:
                        try:
                            r = el.rectangle()
                            cx = (r.left + r.right) // 2
                            cy = (r.top + r.bottom) // 2
                            if x1 <= cx <= x2 and y1 <= cy <= y2:
                                found.append(el)
                        except Exception:
                            continue
                return found

            def find_by_text(els, texts, names=()):
                best = None
                for el in els:
                    try:
                        txt = (el.window_text() or "").strip()
                        nm = (el.element_info.name or "").strip()
                        if txt in texts or nm in texts or \
                                any(s in nm.lower() for s in names):
                            r = el.rectangle()
                            area = r.width() * r.height()
                            if best is None or area < best[0]:
                                best = (area, el)
                    except Exception:
                        continue
                return best[1] if best else None

            def el_center(el):
                r = el.rectangle()
                return (r.left + r.right) // 2, (r.top + r.bottom) // 2

            def open_calendar():
                if not popup_looks_open(pg, cfg, key):
                    pg.click(bx, by)
                    time.sleep(0.8)
                if not popup_looks_open(pg, cfg, key):
                    pg.click(bx, by)
                    time.sleep(0.8)

            def do_calendar():
                open_calendar()
                els = popup_elements()
                print(f"    попап: UIA-элементов в области: {len(els)}")
                for el in els[:150]:
                    try:
                        print(f"    UIA попап: "
                              f"{el.element_info.control_type} "
                              f"имя={el.element_info.name!r} "
                              f"текст={(el.window_text() or '').strip()!r} "
                              f"rect={el.rectangle()}")
                    except Exception:
                        continue
                cell = find_by_text(els, {str(target.day)})
                if cell is None:
                    print("    ячейка дня в UIA не нашлась")
                    return
                try:
                    cell.click_input()
                except Exception as exc:
                    print(f"    UIA-клик по ячейке упал: {exc!r}")
                time.sleep(0.4)
                if uread("календарь UIA-ячейка") != target:
                    cx, cy = el_center(cell)
                    pg.click(cx, cy)
                    time.sleep(0.4)
                pg.press("esc")

            cal_ok = variant("календарь UIA-ячейка", do_calendar)

            # Стрелка месяца: месяц+1 через «>», затем обратно.
            def do_arrow():
                open_calendar()
                els = popup_elements()
                arrow = find_by_text(els, {">", "›", "»"},
                                     ("след", "вперёд", "вперед",
                                      "next", "forward"))
                if arrow is None:
                    print("    стрелка > в UIA не нашлась")
                    return
                try:
                    arrow.click_input()
                except Exception:
                    pg.click(*el_center(arrow))
                time.sleep(0.5)
                els = popup_elements()
                cell = find_by_text(els, {str(target.day)})
                if cell is not None:
                    try:
                        cell.click_input()
                    except Exception:
                        pg.click(*el_center(cell))
                time.sleep(0.4)
                val = uread("стрелка месяца >")
                want_month = (target.month % 12) + 1
                if val is not None and val.month == want_month \
                        and val.day == target.day:
                    works.append("стрелка месяца >")
                    print("    вариант стрелка месяца >: РАБОТАЕТ")
                # Назад, чтобы оставить целевую дату.
                try:
                    open_calendar()
                    els = popup_elements()
                    back = find_by_text(els, {"<", "‹", "«"},
                                        ("назад", "prev", "back"))
                    if back is not None:
                        try:
                            back.click_input()
                        except Exception:
                            pg.click(*el_center(back))
                        time.sleep(0.5)
                        els = popup_elements()
                        cell = find_by_text(els, {str(target.day)})
                        if cell is not None:
                            try:
                                cell.click_input()
                            except Exception:
                                pg.click(*el_center(cell))
                except Exception:
                    pass
                pg.press("esc")

            if cal_ok or True:
                print("  -- вариант: стрелка месяца >")
                try:
                    activate_mango_window(pg)
                    do_arrow()
                except Exception as exc:
                    print(f"    вариант упал: {exc!r}")

            save_crop(key, "after")
            verdict = ("РАБОТАЮТ: " + ", ".join(works)) if works else \
                "НИ ОДИН вариант не изменил поле"
            print(f"=== поле «{label}»: {verdict} ===")
    finally:
        if minimized:
            restore_console()
    print("\nИтог: пришлите этот лог целиком — по нему видно, каким "
          "вариантом дата ставится на вашей машине.")
    return 0


def save_dates_debug_screenshot(pg, cfg, d1: date, d2: date):
    """
    Снимок области полей дат перед «Сформировать» — в папку debug/ рядом
    со скриптом. Если даты выставились не те, по снимку сразу видно, что
    стояло в полях (и не открылся ли календарь).
    """
    try:
        p1 = resolve_point(cfg, "date_from")
        p2 = resolve_point(cfg, "date_to")
        if not p1 or not p2:
            return
        x1 = max(0, min(p1[0], p2[0]) - 230)
        x2 = max(p1[0], p2[0]) + 230
        y1 = max(0, min(p1[1], p2[1]) - 45)
        y2 = max(p1[1], p2[1]) + 45
        img = pg.screenshot(region=(x1, y1, x2 - x1, y2 - y1))
        outdir = SCRIPT_DIR / "debug"
        outdir.mkdir(exist_ok=True)
        name = (f"dates_{d1:%Y%m%d}_{d2:%Y%m%d}_"
                f"{time.strftime('%H%M%S')}.png")
        img.save(outdir / name)
        print(f"    снимок дат для проверки: {outdir / name}")
    except Exception:
        pass


def validate_chunk_file(path, d1: date, d2: date):
    """
    Главная проверка периода — по уже скачанному файлу.

    Все даты строк («Поступил в компанию») обязаны лежать внутри кусочка
    [d1..d2]. Не попали (даты в Mango выставились не те) — файл переименовать
    в *.bad-period, чтобы повторный запуск не пропустил его как «готовый»,
    и остановиться с понятным сообщением.
    Возвращает (число строк, min_dt, max_dt).
    """
    sys.path.insert(0, str(SCRIPT_DIR))
    import merge_csv
    path = Path(path)
    header, rows, _info = merge_csv.read_csv_file(path)
    if header is None:
        return 0, None, None
    col = merge_csv.find_date_column(header)
    dates = []
    for r in rows:
        if col < len(r):
            dt = merge_csv.parse_dt(r[col])
            if dt is not None:
                dates.append(dt)
    if len(rows) >= 1000:
        # Mango обрезает выгрузку на 1000 строк: такой кусочек НЕПОЛНЫЙ,
        # хотя даты в нём могут быть в периоде (теряется хвост второго дня).
        bad_name = path.name + ".bad-period"
        try:
            path.rename(path.with_name(bad_name))
        except OSError:
            bad_name = "(переименовать не удалось)"
        raise RuntimeError(
            f"Файл кусочка {d1:%d.%m.%Y}—{d2:%d.%m.%Y}: {len(rows)} строк — "
            f"Mango обрезал выгрузку на лимите 1000, кусочек НЕПОЛНЫЙ. "
            f"Файл переименован в {bad_name}. Скачайте дни этого кусочка "
            f"по одному (отдельный период на каждый день) и положите файлы "
            f"в raw\\ — склейка подхватит их и уберёт дубли по ID.")
    if not dates:
        return len(rows), None, None
    lo, hi = min(dates), max(dates)
    exp_lo = datetime(d1.year, d1.month, d1.day)
    exp_hi = datetime(d2.year, d2.month, d2.day, 23, 59, 59)
    # Покрытие: в кусочке должны быть звонки первого И последнего дня.
    # Классический сбой «дата по = дате с» даёт файл только с первым днём —
    # такое раньше проходило проверку «внутри периода» молча.
    # Если звонков в какой-то день реально не было (выходной/праздник) —
    # файл после остановки можно переименовать обратно (убрать .bad-period)
    # и перезапустить: resume примет его как готовый кусочек.
    no_first = lo.date() > d1
    no_last = hi.date() < d2
    if lo < exp_lo or hi > exp_hi or no_first or no_last:
        bad_name = path.name + ".bad-period"
        try:
            path.rename(path.with_name(bad_name))
        except OSError:
            bad_name = "(переименовать не удалось)"
        raise RuntimeError(
            f"Файл кусочка {d1:%d.%m.%Y}—{d2:%d.%m.%Y} не соответствует периоду "
            f"{lo:%d.%m.%Y %H:%M} .. {hi:%d.%m.%Y %H:%M}. Похоже, даты «с/по» "
            f"в Mango выставились неверно (клик мимо поля с датой или по значку "
            f"календаря). Файл переименован в {bad_name} и в склейку не попадёт. "
            f"Перекалибруйте поля дат: calibrate.bat — для каждого поля нужны "
            f"две точки, левый край (на «ДД») и правый край (на последние цифры "
            f"года, перед значком календаря). Затем запустите снова. "
            f"Снимок области дат — в папке debug\\.")
    return len(rows), lo, hi


def wait_file_stable(path: Path, timeout_sec: int, pg) -> bool:
    """Ждём, пока файл появится и перестанет расти (Mango дописал его)."""
    deadline = time.time() + timeout_sec
    last_size = -1
    stable_checks = 0
    while time.time() < deadline:
        if path.exists():
            size = path.stat().st_size
            if size > 0 and size == last_size:
                stable_checks += 1
                if stable_checks >= 3:
                    return True
            else:
                stable_checks = 0
            last_size = size
        time.sleep(0.35)
    return path.exists() and path.stat().st_size > 0


def _uia_windows():
    """Список top-level окон через pywinauto или None, если недоступен."""
    try:
        from pywinauto import Desktop
        return Desktop(backend="uia").windows()
    except Exception:
        return None


def try_click_start_export_pywinauto() -> bool:
    """
    Нажать «Начать экспорт» по имени через UI Automation (не зависит от
    позиции кнопки: диалог может быть другого размера/состава кнопок,
    чем при калибровке). False — не нашлось/недоступно, нужен клик по точке.
    """
    windows = _uia_windows()
    if not windows:
        return False
    try:
        fg_hwnd = _foreground_hwnd()
    except Exception:
        fg_hwnd = None

    def _fg_first(win):
        try:
            return 0 if fg_hwnd and win.element_info.handle == fg_hwnd else 1
        except Exception:
            return 1

    for win in sorted(windows, key=_fg_first):
        try:
            if (win.window_text() or "").strip() != "Экспорт":
                continue
            for el in win.descendants():
                try:
                    info = el.element_info
                    if "Начать" in (info.name or "") and \
                            info.control_type in ("Button", "SplitButton"):
                        try:
                            el.click_input()
                        except Exception:
                            el.click()
                        return True
                except Exception:
                    continue
        except Exception:
            continue
    return False


def save_dialog_present():
    """
    True/False — виден ли диалог сохранения Windows («Сохранение»);
    None — проверить не удалось (pywinauto недоступен).
    """
    windows = _uia_windows()
    if windows is None:
        return None
    for win in windows:
        if _is_save_window(win):
            return True
    return False


def export_dialog_present():
    """
    True/False — открыто ли окно «Экспорт» Mango; None — неизвестно.
    Главный сигнал запуска выгрузки: окно «Экспорт» ЗАКРЫЛОСЬ.
    (Раньше детект смотрел только заголовок диалога сохранения и одну
    точку-пиксель: диалог сохранения уже открылся, а скрипт жал пробел
    и кликал по нему, думая, что «Начать экспорт» не нажалась.)
    """
    windows = _uia_windows()
    if windows is None:
        return None
    for win in windows:
        try:
            if (win.window_text() or "").strip() == "Экспорт":
                return True
        except Exception:
            continue
    return False


def _export_dialog_open() -> bool:
    """
    Окно «Экспорт» открыто: по UIA или оно сейчас переднее (UIA это окно
    может не перечислять — в логе от 23.12.2026 именно этот случай:
    диалог был открыт, а проверка UIA говорила «не открылось»).
    """
    if export_dialog_present() is True:
        return True
    title, _cls = _foreground_title_class()
    return title == "Экспорт"


def _filename_field_ok(actual, target: Path) -> bool:
    """В поле имени ровно наш путь или хотя бы наше имя файла?"""
    if not actual:
        return False
    value = actual.strip().strip('"')
    return value == str(target) or value.endswith(target.name)


def _pixel_at(pg, x, y):
    try:
        return pg.screenshot(region=(int(x), int(y), 1, 1)).getpixel((0, 0))
    except Exception:
        return None


def _pixels_changed(before, after) -> bool:
    """Хоть один пиксель из списка изменился заметно?"""
    if not before or not after or len(before) != len(after):
        return False
    return any(_pixel_diff(a, b) > 30 for a, b in zip(before, after))


def _pixel_diff(a, b) -> int:
    if a is None or b is None:
        return 0
    return max(abs(int(a[i]) - int(b[i])) for i in range(min(3, len(a), len(b), 3)))


def _save_filename_edit():
    """Самое нижнее поле Edit в окне «Сохранение» — это «Имя файла»."""
    windows = _uia_windows()
    if not windows:
        return None
    for win in windows:
        try:
            if not _is_save_window(win):
                continue
            edits = []
            for el in win.descendants(control_type="Edit"):
                try:
                    edits.append((el.rectangle().bottom, el))
                except Exception:
                    continue
            if edits:
                edits.sort(key=lambda t: t[0])
                return edits[-1][1]
        except Exception:
            continue
    return None


def focus_save_filename_pywinauto() -> bool:
    el = _save_filename_edit()
    if el is None:
        return False
    try:
        el.click_input()
    except Exception:
        try:
            el.set_focus()
        except Exception:
            return False
    return True


def try_set_save_filename_pywinauto(path_str: str) -> bool:
    """
    Задать имя файла в диалоге сохранения напрямую через UI Automation,
    с чтением обратно: верну True только если в поле легло именно path_str.
    """
    el = _save_filename_edit()
    if el is None:
        return False
    try:
        el.set_focus()
    except Exception:
        pass
    try:
        el.set_edit_text(path_str)
    except Exception:
        pass
    try:
        if (el.window_text() or "").strip().strip('"') == path_str:
            return True
    except Exception:
        pass
    # Запасной вариант внутри элемента: выделить всё и напечатать.
    try:
        el.type_keys("^a")
        el.type_keys(path_str)
        return (el.window_text() or "").strip().strip('"') == path_str
    except Exception:
        return False


def _is_save_window(win) -> bool:
    """Окно диалога сохранения Windows? Заголовок «Сохранение…» или
    класс #32770 со словом «Сохран» в заголовке."""
    try:
        title = (win.window_text() or "").strip()
        if title.startswith("Сохранение"):
            return True
        return win.element_info.class_name == "#32770" and "Сохран" in title
    except Exception:
        return False


def _mango_csv_roots():
    """Где искать файл, сохранившийся под именем Mango: папки приложения
    в AppData, Загрузки, Документы, Рабочий стол."""
    roots = []
    for env in ("APPDATA", "LOCALAPPDATA"):
        value = os.environ.get(env)
        if value:
            roots.append(Path(value))
    home = Path.home()
    roots += [home / "Downloads", home / "Documents", home / "Desktop"]
    seen, out = set(), []
    for r in roots:
        try:
            key = str(r.resolve())
        except Exception:
            key = str(r)
        if key not in seen and r.exists():
            seen.add(key)
            out.append(r)
    return out


def find_fresh_mango_csv(since_ts: float, roots=None):
    """
    Самый свежий файл «История_вызовов_*.csv» (имя по умолчанию от Mango)
    с временем изменения не раньше since_ts. None — ничего такого нет.
    """
    if roots is None:
        roots = _mango_csv_roots()
    best, best_mtime = None, None
    for root in roots:
        root = Path(root)
        if not root.exists():
            continue
        for dirpath, dirnames, filenames in os.walk(str(root)):
            rel = os.path.relpath(dirpath, str(root))
            depth = 0 if rel == "." else rel.count(os.sep) + 1
            if depth >= 4:
                dirnames[:] = []
            for fn in filenames:
                low = fn.lower()
                if not low.endswith(".csv"):
                    continue
                if not low.startswith("история_вызовов"):
                    continue
                cand = Path(dirpath) / fn
                try:
                    st = cand.stat()
                except OSError:
                    continue
                if st.st_size > 0 and st.st_mtime >= since_ts and \
                        (best_mtime is None or st.st_mtime > best_mtime):
                    best, best_mtime = cand, st.st_mtime
    return best


def adopt_fresh_csv(target: Path, since_ts: float, roots=None) -> bool:
    """
    Файл сохранился под именем Mango в его папку — перенести на target.
    (Раньше в этом случае скрипт вечно ждал свой файл в raw\ и «висел».)
    """
    target = Path(target)
    if target.exists() and target.stat().st_size > 0:
        return True
    found = find_fresh_mango_csv(since_ts, roots)
    if found is None:
        found = find_fresh_any_csv(since_ts, roots, exclude_dir=target.parent)
    if found is None:
        return False
    print(f"    подхвачен свежий файл: {found}")
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(found), str(target))
        return target.exists() and target.stat().st_size > 0
    except OSError:
        return False


def _click_save_button_pywinauto() -> bool:
    """Нажать кнопку «Сохранить» диалога сохранения по имени (UIA)."""
    windows = _uia_windows()
    if not windows:
        return False
    for win in windows:
        try:
            if not _is_save_window(win):
                continue
            for el in win.descendants(control_type="Button"):
                try:
                    if (el.element_info.name or "").strip() in ("Сохранить", "Save"):
                        try:
                            el.click_input()
                        except Exception:
                            el.click()
                        return True
                except Exception:
                    continue
        except Exception:
            continue
    return False


def find_fresh_any_csv(since_ts: float, roots=None, exclude_dir=None):
    """
    Любой свежий .csv в местах сохранения Mango (запасной вариант, если
    файл сохранился не под именем «История_вызовов…»). Нашу папку raw/
    и наши mango_*.csv не трогаем; период потом проверит validate.
    """
    if roots is None:
        roots = _mango_csv_roots()
    excluded = None
    if exclude_dir is not None:
        try:
            excluded = str(Path(exclude_dir).resolve())
        except Exception:
            excluded = str(exclude_dir)
    best, best_mtime = None, None
    for root in roots:
        root = Path(root)
        if not root.exists():
            continue
        for dirpath, dirnames, filenames in os.walk(str(root)):
            rel = os.path.relpath(dirpath, str(root))
            depth = 0 if rel == "." else rel.count(os.sep) + 1
            if depth >= 4:
                dirnames[:] = []
            if excluded:
                try:
                    if str(Path(dirpath).resolve()) == excluded:
                        dirnames[:] = []
                        continue
                except Exception:
                    pass
            for fn in filenames:
                low = fn.lower()
                if not low.endswith(".csv") or low.startswith("mango_"):
                    continue
                cand = Path(dirpath) / fn
                try:
                    st = cand.stat()
                except OSError:
                    continue
                if st.st_size > 0 and st.st_mtime >= since_ts and \
                        (best_mtime is None or st.st_mtime > best_mtime):
                    best, best_mtime = cand, st.st_mtime
    return best


def _foreground_title_class():
    """(заголовок, класс) переднего окна через Win32; ('',''), если нельзя."""
    try:
        hwnd = _foreground_hwnd()
        if not hwnd:
            return "", ""
        title = _window_title(hwnd) or ""
        buf = ctypes.create_unicode_buffer(256)
        ctypes.windll.user32.GetClassNameW(int(hwnd), buf, 256)
        return title.strip(), buf.value
    except Exception:
        return "", ""


def _bring_save_dialog_front(pg) -> bool:
    """
    Поднять диалог сохранения на передний план через Win32, даже если он
    открылся в фоне (foreground-lock Windows / поверх другое окно,
    например Проводник). True — теперь диалог передний.
    """
    try:
        user32 = ctypes.windll.user32
        matches = []
        CB = ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p,
                                ctypes.c_void_p)

        def cb(hwnd, _param):
            try:
                if not user32.IsWindowVisible(hwnd):
                    return True
                title = (_window_title(hwnd) or "").strip()
                buf = ctypes.create_unicode_buffer(256)
                user32.GetClassNameW(hwnd, buf, 256)
                if title.startswith("Сохранение") or "Сохран" in title:
                    matches.append((0, hwnd))
                elif buf.value == "#32770":
                    matches.append((1, hwnd))
            except Exception:
                pass
            return True

        user32.EnumWindows(CB(cb), 0)
        if not matches:
            return False
        matches.sort(key=lambda t: t[0])
        hwnd = matches[0][1]
        user32.BringWindowToTop(hwnd)
        user32.SetForegroundWindow(hwnd)
        if _foreground_is_save_dialog():
            return True
        # Клик по центру окна надёжно даёт ему фокус.
        class _RECT(ctypes.Structure):
            _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long),
                        ("right", ctypes.c_long), ("bottom", ctypes.c_long)]

        rect = _RECT()
        if user32.GetWindowRect(hwnd, ctypes.byref(rect)):
            pg.click((rect.left + rect.right) // 2,
                     (rect.top + rect.bottom) // 2)
        return _foreground_is_save_dialog()
    except Exception:
        return False


def _foreground_is_save_dialog() -> bool:
    """Переднее окно — диалог сохранения (Win32: заголовок «Сохранение…»
    или класс #32770). Только передний план важен для клавиатуры!"""
    title, cls = _foreground_title_class()
    return title.startswith("Сохранение") or "Сохран" in title or cls == "#32770"


def _wait_save_dialog_closed(pg, timeout_sec: int) -> bool:
    """Дождаться, пока диалог сохранения уйдёт с переднего плана."""
    deadline = time.monotonic() + timeout_sec
    while time.monotonic() < deadline:
        if not _foreground_is_save_dialog():
            return True
        time.sleep(0.4)
    return not _foreground_is_save_dialog()


def _save_dialog_likely_open() -> bool:
    """
    Диалог сохранения открыт: видит UIA, или переднее окно — диалог
    («Сохранение…» / класс #32770). UIA этот диалог может не видеть
    вообще — тогда работает только передний план (Win32).
    """
    if save_dialog_present() is True:
        return True
    return _foreground_is_save_dialog()


def _set_save_filename_every_way(pg, target: Path) -> bool:
    """
    Задать имя файла тремя способами, каждый раз с чтением обратно через
    UIA: set_edit_text -> клик по полю+Ctrl+A+вставка -> type_keys.
    True — в поле легло именно str(target).
    """
    path_str = str(target)
    el = _save_filename_edit()
    if el is not None:
        try:
            el.set_edit_text(path_str)
        except Exception:
            pass
        try:
            if (el.window_text() or "").strip().strip('"') == path_str:
                return True
        except Exception:
            pass
    el = _save_filename_edit()
    if el is not None:
        try:
            rect = el.rectangle()
            pg.click((rect.left + rect.right) // 2,
                     (rect.top + rect.bottom) // 2)
        except Exception:
            focus_save_filename_pywinauto()
        pg.hotkey("ctrl", "a")
        paste_text(pg, path_str)
        time.sleep(0.2)
        el = _save_filename_edit() or el
        try:
            if (el.window_text() or "").strip().strip('"') == path_str:
                return True
        except Exception:
            pass
        try:
            el.type_keys("^a", set_focus=True)
            el.type_keys(path_str, set_focus=True)
            if (el.window_text() or "").strip().strip('"') == path_str:
                return True
        except Exception:
            pass
        return False
    # Элемент не нашёлся, но диалог, похоже, открыт (или UIA слеп):
    # фокус при открытии обычно уже в поле имени — вставка + проверка
    # чтением буфера обмена. Если диалог подтверждённо закрыт — не печатаем.
    if save_dialog_present() is False and not _save_dialog_likely_open():
        print("    диалог сохранения не виден (UIA и передний план) — "
              "ввод с клавиатуры пропущен")
        return False
    _bring_save_dialog_front(pg)
    # Диалог на переднем плане? Печатаем только тогда (фокус в поле имени),
    # с повторением и проверкой буфером обмена после каждой попытки.
    for attempt in range(3):
        fg_deadline = time.monotonic() + 3
        while time.monotonic() < fg_deadline and \
                not _foreground_is_save_dialog():
            time.sleep(0.25)
        pg.hotkey("ctrl", "a")
        paste_text(pg, path_str)
        time.sleep(0.2)
        pg.hotkey("ctrl", "a")
        pg.hotkey("ctrl", "c")
        time.sleep(0.15)
        actual = get_clipboard_text()
        if _filename_field_ok(actual, target):
            return True
        print(f"    поле имени по буферу (попытка {attempt + 1}): {actual!r}")
    return False


def save_via_dialog(pg, target: Path, timeout_sec: int) -> bool:
    """
    Дождаться диалога сохранения и сохранить файл именно под нашим именем
    в нашу папку. ВАЖНО: без Alt+N — на русской раскладке Alt+N это Alt+Т,
    он уводит фокус с поля имени файла, и Enter сохраняет под именем
    по умолчанию от Mango.

    Если имя задать не удалось и файл ушёл под именем Mango в его папку —
    сами находим свежий «История_вызовов_*.csv» (или любой свежий .csv)
    и переносим на target, вместо того чтобы вечно ждать свой файл.

    Диалог сохранения UIA может не видеть вообще (по логу от 22.12.2026
    именно так) — тогда ориентируемся на переднее окно через Win32:
    печатаем путь вслепую с проверкой буфером обмена и повторяем ввод,
    если диалог подтверждённо на переднем плане.
    """
    target = Path(target)
    since_ts = time.time() - 20  # файл мог начаться писаться чуть раньше
    deadline = time.monotonic() + 10
    while time.monotonic() < deadline:
        if _save_dialog_likely_open() or save_dialog_present() is not False:
            break
        _bring_save_dialog_front(pg)  # мог открыться в фоне — поднять наверх
        if _save_dialog_likely_open():
            break
        time.sleep(0.3)
    _ft, _fc = _foreground_title_class()
    print(f"    диалог сохранения виден: {_save_dialog_likely_open()} "
          f"(переднее окно: {_ft!r}/{_fc})")

    def _named_and_saved() -> bool:
        if _set_save_filename_every_way(pg, target):
            print("    имя файла задано и проверено")
        else:
            print("    имя файла задать не удалось — сохраняю как есть "
                  "и подхвачу файл с именем Mango сам")
        pressed = False
        if _click_save_button_pywinauto():
            pressed = True
        elif _foreground_is_save_dialog() or save_dialog_present() is True:
            pg.press("enter")
            pressed = True
        elif _bring_save_dialog_front(pg) and _foreground_is_save_dialog():
            pg.press("enter")
            pressed = True
        else:
            print("    диалог сохранения не на переднем плане — "
                  "Enter не нажимаю")
        print("    сохраняю…")
        if pressed:
            if _wait_save_dialog_closed(pg, 15):
                print("    диалог сохранения закрылся")
            else:
                print("    диалог всё ещё открыт — снимок, Enter ещё раз")
                save_debug_screenshot(pg)
                pg.press("enter")
                _wait_save_dialog_closed(pg, 10)
        return wait_file_stable(target, 10, pg)

    def _adopted() -> bool:
        if adopt_fresh_csv(target, since_ts):
            print(f"    файл сохранился под именем Mango — перенёс в "
                  f"{target.name}")
            return target.exists() and target.stat().st_size > 0
        return False

    if _named_and_saved():
        return True
    if _adopted():
        return True
    # Снимок текущего состояния: если диалог/ошибка на переднем плане —
    # закрыть её и повторить ввод один раз.
    save_debug_screenshot(pg)
    if _save_dialog_likely_open():
        pg.press("enter")  # закрыть возможную ошибку поверх диалога
        time.sleep(1.0)
        if _named_and_saved():
            return True
        if _adopted():
            return True
    if wait_file_stable(target, min(int(timeout_sec), 60), pg):
        return True
    if _adopted():
        return True
    return False

def _top_level_titles(windows=None):
    """Заголовки всех top-level окон (детект «появилось новое окно»)."""
    if windows is None:
        windows = _uia_windows()
    titles = set()
    for win in windows or []:
        try:
            title = (win.window_text() or "").strip()
            if title:
                titles.add(title)
        except Exception:
            continue
    return titles


def _post_wm_close(hwnd) -> bool:
    """WM_CLOSE окну через Win32 (pywinauto close() Qt-окно может проигнорировать)."""
    try:
        return bool(ctypes.windll.user32.PostMessageW(int(hwnd), 0x0010, 0, 0))
    except Exception:
        return False


def _close_one_window(win, pg, title: str):
    """
    Закрыть одно окно всеми способами; возвращает имя сработавшего
    способа или None. После каждого способа проверяем, что окно исчезло.
    """
    is_save = title.startswith("Сохранение")

    def _present() -> bool:
        for t in _top_level_titles():
            if t.startswith("Сохранение") if is_save else t == title:
                return True
        return False

    # 1) pywinauto close()
    try:
        win.close()
    except Exception:
        pass
    time.sleep(0.3)
    if not _present():
        return "close() pywinauto"
    # 2) WM_CLOSE напрямую окну
    try:
        hwnd = win.element_info.handle
    except Exception:
        hwnd = None
    if hwnd and _post_wm_close(hwnd):
        time.sleep(0.3)
        if not _present():
            return "WM_CLOSE"
    # 3) кнопка «Закрыть» в заголовке окна через UIA
    try:
        for el in win.descendants(control_type="Button"):
            try:
                info = el.element_info
                if (info.name or "").strip() in ("Close", "Закрыть") or \
                        (info.automation_id or "") == "Close":
                    try:
                        el.click_input()
                    except Exception:
                        el.click()
                    time.sleep(0.3)
                    if not _present():
                        return "кнопка «Закрыть»"
                    break
            except Exception:
                continue
    except Exception:
        pass
    # 4) клик по «✕» в заголовке окна по координатам его UIA-прямоугольника
    try:
        rect = win.rectangle()
        pg.click(rect.right - 14, rect.top + 14)
        time.sleep(0.3)
        if not _present():
            return "клик по «✕»"
    except Exception:
        pass
    # 5) фокус на окно + Esc
    try:
        win.set_focus()
    except Exception:
        pass
    pg.press("esc")
    time.sleep(0.3)
    if not _present():
        return "Esc"
    return None


def _wait_until(predicate, timeout_sec, interval=0.3) -> bool:
    """
    Ждать predicate() с проверками каждые interval сек, не дольше timeout_sec.
    Сначала проверяем ДО первого сна: если условие уже выполнено (окно
    «Экспорт» после клика открывается мгновенно), возвращаемся сразу,
    без слепого ожидания. Лимит итераций — страховка от вечного цикла.
    """
    interval = interval if interval and interval > 0 else 0.3
    deadline = time.monotonic() + max(0.0, timeout_sec)
    max_iter = int(timeout_sec / interval) + 3
    for _ in range(max_iter):
        try:
            if predicate():
                return True
        except Exception:
            pass
        if time.monotonic() >= deadline:
            break
        time.sleep(interval)
    try:
        return bool(predicate())
    except Exception:
        return False


def _wait_table_formed(timeout_sec) -> bool:
    """
    После «Сформировать» — ждать, пока область таблицы перестанет
    перерисовываться (два одинаковых снимка подряд), вместо слепой паузы
    form_wait_sec целиком. Минимум 2 сек: Mango нужно время на запрос.
    Нет снимка окна (UIA недоступен) — досыпаем остаток старой паузы.
    True — таблица стабильна; False — таймаут/фолбэк (продолжаем как раньше).
    """
    min_sec = min(2.0, timeout_sec)
    time.sleep(min_sec)
    remaining = timeout_sec - min_sec
    if remaining <= 0:
        return False

    def _table_hash():
        img, _rect = _window_image()
        if img is None:
            return None
        w, h = img.size
        crop = img.crop((int(w * 0.05), int(h * 0.35),
                         int(w * 0.95), int(h * 0.9)))
        return hash(crop.tobytes())

    try:
        prev = _table_hash()
        if prev is None:
            raise RuntimeError("нет снимка окна Mango")
        deadline = time.monotonic() + remaining
        while time.monotonic() < deadline:
            time.sleep(0.4)
            cur = _table_hash()
            if cur is not None and cur == prev:
                return True
            if cur is not None:
                prev = cur
        return False
    except Exception:
        time.sleep(remaining)
        return False


def _close_export_after_chunk(pg, cfg) -> bool:
    """
    Закрыть окно «Экспорт» крестиком из калибровки (если задан).
    Mango окно после сохранения не закрывает, и висящий диалог мешает
    следующему кусочку. Точки нет (старая калибровка) — шаг пропускается.
    """
    if resolve_point(cfg, "btn_close_export") is None:
        return False
    click_point(pg, cfg, "btn_close_export", "крестик окна «Экспорт»")
    print("    закрыл окно «Экспорт» после отчёта")
    _wait_until(lambda: not _export_dialog_open(), 2.0, 0.25)
    return True


def close_leftover_dialogs(pg) -> bool:
    """
    Закрыть висящие окна «Экспорт»/«Сохранение» от прошлого кусочка:
    окно «Экспорт» Mango оставляет открытым после сохранения, и оно
    мешает следующему кусочку. Закрываем всеми способами с проверкой.
    True — хоть одно окно закрылось.
    """
    windows = _uia_windows()
    if not windows:
        return False
    closed = False
    for win in list(windows):
        try:
            title = (win.window_text() or "").strip()
        except Exception:
            continue
        if title != "Экспорт" and not title.startswith("Сохранение"):
            continue
        if title.startswith("Сохранение"):
            save_debug_screenshot(pg)
        method = _close_one_window(win, pg, title)
        if method:
            print(f"    закрыл окно «{title}» ({method})")
            closed = True
        else:
            print(f"    НЕ смог закрыть окно «{title}» — осталось на экране, "
                  f"продолжаю так")
            save_debug_screenshot(pg)
    return closed

class _TeeStream:
    """Поток, дублирующий вывод в несколько мест (консоль + файл лога)."""

    def __init__(self, *streams):
        self._streams = streams

    def write(self, data):
        for s in self._streams:
            try:
                s.write(data)
            except Exception:
                pass
        return len(data) if data else 0

    def flush(self):
        for s in self._streams:
            try:
                s.flush()
            except Exception:
                pass


def _install_run_log():
    """Весь вывод запуска — ещё и в debug\\run_<дата_время>.log (UTF-8),
    чтобы по логу было видно, где именно остановилось."""
    try:
        debug_dir = SCRIPT_DIR / "debug"
        debug_dir.mkdir(parents=True, exist_ok=True)
        log_path = debug_dir / (
            "run_" + datetime.now().strftime("%Y%m%d_%H%M%S") + ".log")
        handle = open(log_path, "a", encoding="utf-8")
        sys.stdout = _TeeStream(sys.stdout, handle)
        sys.stderr = _TeeStream(sys.stderr, handle)
        print(f"Лог запуска: {log_path}")
        return log_path
    except Exception:
        return None



def run_merge(raw_dir: Path, out_dir: Path, cfg: dict):
    """Финальная склейка в месячные файлы (merge_csv.py рядом со скриптом)."""
    sys.path.insert(0, str(SCRIPT_DIR))
    import merge_csv
    print("\nСобираю месячные файлы из всех кусочков…")
    stats = merge_csv.merge_folder(
        raw_dir, out_dir=out_dir,
        encoding=cfg.get("merge_encoding", "cp1251"))
    print(merge_csv.render_report(stats))
    return stats


REQUIRED_POINTS = ("date_from", "date_to", "btn_form", "btn_export_csv",
                   "btn_start_export")


def run_export(cfg: dict, start: date, end: date, chunk_days: int,
               raw_dir: Path, out_dir: Path, form_wait=None, force=False,
               only_days=None):
    # Предпроверка до pyautogui и до отсчёта: без калибровки кликать некуда.
    if not cfg.get("use_enter_for_start_export"):
        needed = REQUIRED_POINTS
    else:
        needed = tuple(k for k in REQUIRED_POINTS if k != "btn_start_export")
    missing = [k for k in needed if resolve_point(cfg, k) is None]
    if missing:
        print("Сначала нужна калибровка: не заданы позиции "
              + ", ".join(missing) + ".\n"
              "Откройте Mango на экране «История вызовов» и запустите:\n"
              "    python mango_auto_export.py --calibrate\n"
              "(или двойной клик по calibrate.bat)")
        return 2
    pg = gui()
    chunks = chunks_for_period(start, end, chunk_days, only_days)
    raw_dir.mkdir(parents=True, exist_ok=True)
    form_wait = cfg["form_wait_sec"] if form_wait is None else form_wait

    if only_days:
        print(f"Отдельные дни: {len(chunks)} дн. "
              f"({chunks[0][0]:%d.%m.%Y} … {chunks[-1][0]:%d.%m.%Y})")
    else:
        print(f"Период {start:%d.%m.%Y} — {end:%d.%m.%Y}: "
              f"{len(chunks)} кусочк(ов) по {chunk_days} дн.")
    print(f"Сырьё: {raw_dir}\nМесячные файлы: {out_dir}")
    print("\nЧерез 5 секунд начну. Не трогайте мышь и клавиатуру!\n"
          "Стоп: мышь в угол экрана или Ctrl+C.")
    for i in range(5, 0, -1):
        print(f"    {i}…", end="\r", flush=True)
        time.sleep(1)
    print("    Поехали.          ")

    # Окно консоли посреди экрана перекрывает диалог экспорта Mango:
    # сворачиваем себя на время кликов и возвращаемся в конце / при ошибке.
    minimized = minimize_console()
    if not minimized:
        print("    (не смог свернуть окно консоли — отодвиньте его в угол, "
              "чтобы не перекрывало Mango)")
    done = skipped = 0
    try:
        for idx, (d1, d2) in enumerate(chunks, 1):
            try:
                target = raw_dir / chunk_filename(d1, d2)
                print(f"\n[{idx}/{len(chunks)}] {d1:%d.%m.%Y} — {d2:%d.%m.%Y} "
                      f"-> {target.name}")
                if target.exists() and target.stat().st_size > 0 and not force:
                    print("    уже есть, пропускаю (resume)")
                    skipped += 1
                    continue

                if close_leftover_dialogs(pg):
                    print("    закрыл висящий диалог от прошлого кусочка")
                fill_date(pg, cfg, "date_from", "с", d1)
                fill_date(pg, cfg, "date_to", "по", d2)
                save_dates_debug_screenshot(pg, cfg, d1, d2)
                click_point(pg, cfg, "btn_form", "кнопка «Сформировать»")
                print(f"    сформировано, жду таблицу (макс. {form_wait} сек)…")
                if _wait_table_formed(form_wait):
                    print("    таблица готова")
                else:
                    print("    таблица не стабилизировалась вовремя — продолжаю")

                click_point(pg, cfg, "btn_export_csv", "кнопка «Экспорт в CSV»")
                # Окно «Экспорт» открывается мгновенно — ждём по факту
                # открытия (поллинг), а не слепые export_dialog_wait_sec.
                _export_open_now = lambda: (export_dialog_present() is not False
                                            or _export_dialog_open())
                _wait_until(_export_open_now, cfg["export_dialog_wait_sec"], 0.25)

                for _open_try in range(3):
                    if _export_open_now():
                        break
                    print("    окно «Экспорт» не открылось — нажимаю "
                          "«Экспорт в CSV» ещё раз")
                    click_point(pg, cfg, "btn_export_csv",
                                "кнопка «Экспорт в CSV»")
                    _wait_until(_export_open_now,
                                cfg["export_dialog_wait_sec"], 0.25)

                # Запуск экспорта: кнопка по имени (pywinauto) / клик по точке.
                # Успех: появился диалог сохранения, ИЛИ закрылось окно
                # «Экспорт» (главный сигнал), ИЛИ изменился пиксель в
                # окрестности кнопки. Пробел жмём, только если окно «Экспорт»
                # подтверждённо ещё открыто, — иначе он летит в поле имени
                # уже открытого диалога сохранения.
                started = False
                start_xy = resolve_point(cfg, "btn_start_export")
                probe_pts = []
                if start_xy:
                    sx0, sy0 = start_xy
                    probe_pts = [(sx0, sy0), (sx0 - 140, sy0), (sx0 + 140, sy0),
                                 (sx0, sy0 - 120), (sx0 - 140, sy0 - 120),
                                 (sx0 + 140, sy0 - 120), (sx0, sy0 - 240)]
                before_px = [_pixel_at(pg, x, y) for x, y in probe_pts]
                before_titles = _top_level_titles()
                export_was_open = export_dialog_present() is True or _export_dialog_open()

                def _dialog_changed():
                    if not probe_pts:
                        return False
                    after = [_pixel_at(pg, x, y) for x, y in probe_pts]
                    return _pixels_changed(before_px, after)

                def _export_started():
                    if _foreground_is_save_dialog():
                        return True  # диалог сохранения на переднем плане
                    if save_dialog_present() is True:
                        return True
                    if export_was_open and export_dialog_present() is False:
                        return True  # окно «Экспорт» было открыто и закрылось
                    if _top_level_titles() - before_titles:
                        return True  # появилось новое окно (диалог сохранения)
                    return _dialog_changed()

                if cfg.get("use_enter_for_start_export"):
                    pg.press("enter")
                    started = _wait_until(_export_started, 2.0, 0.3)
                for attempt in range(3):
                    if started:
                        break
                    if try_click_start_export_pywinauto():
                        print("    кнопка «Начать экспорт» нажата по имени (pywinauto)")
                    else:
                        click_point(pg, cfg, "btn_start_export",
                                    "кнопка «Начать экспорт»")
                    if _wait_until(_export_started, 2.0, 0.3):
                        started = True
                        break
                    if export_dialog_present() is None \
                            and save_dialog_present() is None:
                        # UIA недоступен вовсе: пробел по сфокусированной кнопке.
                        pg.press("space")
                        time.sleep(1)
                        started = True
                        break
                    # Окно «Экспорт» ещё на экране: пробел по кнопке, проверка ещё раз.
                    pg.press("space")
                    if _wait_until(_export_started, 2.0, 0.3):
                        started = True
                        break
                    print(f"    диалог экспорта ещё открыт? попытка {attempt + 1}: "
                          f"снимок в debug и пробую ещё раз")
                    save_debug_screenshot(pg)
                if not started:
                    raise RuntimeError(
                        "Диалог экспорта открылся, но выгрузка не запускается: "
                        "кнопку «Начать экспорт» не удалось нажать. Снимок диалога — "
                        "в папке debug (save_dialog_*.png). Перекалибруйте кнопку "
                        "«Начать экспорт» при открытом диалоге экспорта "
                        "(calibrate.bat) и запустите снова — готовых кусочков нет, "
                        "работа начнётся с первого.")
                # Паузы перед диалогом сохранения не делаем: save_via_dialog
                # сам ждёт его поллингом и поднимает на передний план.

                # Сохранить под нашим именем в нашу папку (см. save_via_dialog:
                # без Alt+N, с проверкой; при ошибке диалога — снимок и повтор).
                saved = save_via_dialog(pg, target, cfg["file_wait_timeout_sec"])
                if not saved:
                    raise RuntimeError(
                        f"Файл {target.name} не появился за "
                        f"{cfg['file_wait_timeout_sec']} сек. Проверьте диалог "
                        f"сохранения в Mango и увеличьте паузы в config.json "
                        f"(save_dialog_wait_sec / form_wait_sec), затем повторите "
                        f"запуск — готовые кусочки пропустятся сами.")
                rows_count, lo, hi = validate_chunk_file(target, d1, d2)
                rng = (f", даты в файле {lo:%d.%m.%Y %H:%M}..{hi:%d.%m.%Y %H:%M}"
                       if lo else "")
                print(f"    готово: {target.stat().st_size} байт, строк: {rows_count}{rng}")
                done += 1
                _close_export_after_chunk(pg, cfg)
                time.sleep(min(cfg["between_chunks_sec"], 0.5))
            except RuntimeError:
                save_debug_screenshot(pg)
                print(f"\nОСТАНОВКА на кусочке {idx}/{len(chunks)} ({d1:%d.%m.%Y}—{d2:%d.%m.%Y}). Снимок экрана — в папке debug. Исправьте причину (текст выше) и запустите снова: готовые кусочки пропустятся сами.")
                raise
    finally:
        if minimized:
            restore_console()

    print(f"\nВыгрузка завершена: сделано {done}, пропущено готовых {skipped}.")
    run_merge(raw_dir, out_dir, cfg)
    return 0


def parse_date_arg(text: str) -> date:
    try:
        return date.fromisoformat(text)
    except ValueError:
        raise argparse.ArgumentTypeError(
            f"Дата должна быть в формате ГГГГ-ММ-ДД, а не «{text}»")


def main(argv=None):
    _install_run_log()
    parser = argparse.ArgumentParser(
        description="Автовыгрузка Истории вызовов Mango по кусочкам + склейка по месяцам")
    parser.add_argument("--calibrate", action="store_true",
                        help="один раз: запомнить позиции полей и кнопок")
    parser.add_argument("--dry-run", action="store_true",
                        help="только показать план кусочков, ничего не кликать")
    parser.add_argument("--merge-only", action="store_true",
                        help="только склеить уже скачанные CSV в месячные файлы")
    parser.add_argument("--start", type=parse_date_arg, default=None,
                        help="дата начала, ГГГГ-ММ-ДД (напр. 2026-07-01)")
    parser.add_argument("--end", type=parse_date_arg, default=None,
                        help="дата окончания включительно, ГГГГ-ММ-ДД")
    parser.add_argument("--chunk-days", type=int, default=None,
                        help="дней в одном кусочке (по умолчанию из config, 2)")
    parser.add_argument("--only-days", default=None,
                        help="качать только эти дни по одному, через запятую: "
                             "2026-09-02,2026-09-28 (докачка дней, обрезанных "
                             "лимитом Mango 1000 строк)")
    parser.add_argument("--folder", default=None, help="папка сырых CSV")
    parser.add_argument("--out", default=None, help="папка месячных файлов")
    parser.add_argument("--form-wait", type=int, default=None,
                        help="секунд ждать таблицу после «Сформировать»")
    parser.add_argument("--force", action="store_true",
                        help="перевыгружать даже уже скачанные кусочки")
    parser.add_argument("--probe-date", action="store_true",
                        help="самопроверка полей дат: каким способом дата "
                             "ставится и читается на этой машине (ничего не "
                             "выгружает)")
    args = parser.parse_args(argv)

    # pyautogui нужен только для реальной работы с GUI.
    cfg = load_config(create=args.calibrate)

    if args.calibrate:
        return calibrate(cfg)

    if args.probe_date:
        try:
            return probe_date(cfg)
        except Exception:
            traceback.print_exc()
            print("Проверка упала с ошибкой выше — пришлите этот текст сюда.")
            return 1

    raw_dir = resolve_dir(args.folder or cfg["folder"])
    out_dir = resolve_dir(args.out or cfg["out"])

    if args.merge_only:
        run_merge(raw_dir, out_dir, cfg)
        return 0

    only_days = None
    if args.only_days:
        try:
            only_days = parse_only_days(args.only_days)
        except ValueError:
            parser.error(f"Неверный формат --only-days: {args.only_days!r} "
                         "(нужно ГГГГ-ММ-ДД через запятую)")
        if not only_days:
            parser.error("--only-days пуст")
        if args.start is None:
            args.start = only_days[0]
        if args.end is None:
            args.end = only_days[-1]
    if args.start is None or args.end is None:
        parser.error("Нужны --start и --end, например: "
                     "--start 2026-07-01 --end 2026-09-30 "
                     "(или --only-days 2026-09-02,2026-09-28)")
    chunk_days = args.chunk_days or cfg["chunk_days"]
    chunks = chunks_for_period(args.start, args.end, chunk_days, only_days)

    if args.dry_run:
        print(f"Период {args.start} — {args.end}, кусочков: {len(chunks)} "
              f"по {chunk_days} дн., сырьё -> {raw_dir}, месяцы -> {out_dir}")
        for d1, d2 in chunks:
            exists = (raw_dir / chunk_filename(d1, d2)).exists()
            print(f"  {d1:%d.%m.%Y}—{d2:%d.%m.%Y}  "
                  f"{chunk_filename(d1, d2)}{'  [уже есть]' if exists else ''}")
        return 0

    try:
        return run_export(cfg, args.start, args.end, chunk_days,
                          raw_dir, out_dir,
                          form_wait=args.form_wait, force=args.force,
                          only_days=only_days)
    except KeyboardInterrupt:
        print("\nОстановлено пользователем. Повторный запуск продолжит "
              "с места: готовые кусочки будут пропущены.")
        return 130
    except RuntimeError as exc:
        print(f"\nОШИБКА: {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
