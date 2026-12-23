#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Тесты склейки и планирования кусочков. Запуск: python -m unittest -v"""

import csv
import io
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import merge_csv
import mango_auto_export as auto

HEADER = [
    "Направление", "Запись разговора", "Поступил в компанию",
    "Поступил на группу", "Группа", "Длительность",
    "Кто звонил", "Телефон (Кто звонил)", "Кому звонил", "Куда звонил",
]


def write_chunk(path, rows, header=HEADER, encoding="cp1251", delimiter=";"):
    with open(path, "w", encoding=encoding, newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter, lineterminator="\r\n")
        writer.writerow(header)
        writer.writerows(rows)


def read_out(path):
    text = path.read_bytes().decode("cp1251")
    rows = list(csv.reader(io.StringIO(text), delimiter=";"))
    return rows[0], rows[1:]


def row(dt, phone="79150000001", extra=""):
    return ["Входящий внешний", "Есть", dt, dt, "Voxys MK", "00:01:00",
            "Абонент", phone, "Сотрудник Тест", extra]


class ParseDtTest(unittest.TestCase):
    def test_mango_raw_format(self):
        dt = merge_csv.parse_dt("05.07.2026 08:50")
        self.assertEqual((dt.year, dt.month, dt.day, dt.hour, dt.minute),
                         (2026, 7, 5, 8, 50))

    def test_excel_resaved_format(self):
        dt = merge_csv.parse_dt("01.07.2026 8:30")
        self.assertEqual((dt.hour, dt.minute), (8, 30))

    def test_with_seconds_and_date_only(self):
        self.assertEqual(merge_csv.parse_dt("05.07.2026 08:50:31").second, 31)
        self.assertEqual(merge_csv.parse_dt("05.07.2026").day, 5)

    def test_garbage_returns_none(self):
        self.assertIsNone(merge_csv.parse_dt(""))
        self.assertIsNone(merge_csv.parse_dt("не дата"))
        self.assertIsNone(merge_csv.parse_dt(None))


class ChunkRangesTest(unittest.TestCase):
    def test_two_day_tiling_july(self):
        chunks = auto.chunk_ranges(date(2026, 7, 1), date(2026, 7, 31), 2)
        self.assertEqual(len(chunks), 16)
        self.assertEqual(chunks[0], (date(2026, 7, 1), date(2026, 7, 2)))
        self.assertEqual(chunks[-1], (date(2026, 7, 31), date(2026, 7, 31)))
        # без перекрытий и без дырок
        covered = []
        for d1, d2 in chunks:
            cur = d1
            while cur <= d2:
                covered.append(cur)
                cur += __import__("datetime").timedelta(days=1)
        self.assertEqual(covered[0], date(2026, 7, 1))
        self.assertEqual(covered[-1], date(2026, 7, 31))
        self.assertEqual(len(covered), len(set(covered)))

    def test_cross_month_with_clamp(self):
        chunks = auto.chunk_ranges(date(2026, 7, 30), date(2026, 8, 2), 2)
        self.assertEqual(chunks, [(date(2026, 7, 30), date(2026, 7, 31)),
                                  (date(2026, 8, 1), date(2026, 8, 2))])
        self.assertEqual(auto.chunk_filename(*chunks[0]),
                         "mango_2026-07-30_2026-07-31.csv")

    def test_invalid(self):
        with self.assertRaises(ValueError):
            auto.chunk_ranges(date(2026, 8, 2), date(2026, 8, 1), 2)
        with self.assertRaises(ValueError):
            auto.chunk_ranges(date(2026, 8, 1), date(2026, 8, 2), 0)

    def test_fill_date_by_sections_and_unverifiable_field(self):
        # Модель поля Mango: секции дня/месяца/года по x, справа календарь
        # (x>=640 — попап, ввод потерян). Буфер обмена всегда пуст
        # (Ctrl+C в поле игнорируется, как в настоящем Mango).
        class FakePG:
            def __init__(self):
                self.seg = {"day": "28", "month": "02", "year": "2026"}
                self.popup_open = False
                self.focused = False
                self.current = None
            def click(self, x, y):
                self.popup_open = x >= 640
                self.focused = True
                self.current = ("day" if x < 570 else
                                "month" if x < 605 else "year")
            def hotkey(self, *keys):
                pass
            def write(self, text, interval=0.0):
                if self.popup_open or not self.focused or not self.current:
                    return
                digits = "".join(c for c in text if c.isdigit())
                if not digits:
                    return
                if len(digits) >= 8 and self.current == "day":
                    # Настоящий виджет: 8 цифр подряд продвигают секции.
                    self.seg["day"] = digits[0:2]
                    self.seg["month"] = digits[2:4]
                    self.seg["year"] = digits[4:8]
                else:
                    self.seg[self.current] = digits
            def press(self, key):
                if key == "tab":
                    self.focused = False

        cfg = dict(auto.DEFAULT_CONFIG)
        orig_get = auto.get_clipboard_text
        orig_windll = getattr(auto.ctypes, "windll", None)
        try:
            auto.ctypes.windll = object()        # маркер «Windows»
            auto.get_clipboard_text = lambda: ""  # буфер всегда пуст

            # 1) двухточечная калибровка: секции кликаются по отдельности
            pg = FakePG()
            cfg["date_to"] = {"x": 550, "x_right": 650, "y": 100}
            auto.fill_date(pg, cfg, "date_to", "по", date(2026, 7, 2))
            self.assertEqual(pg.seg, {"day": "02", "month": "07",
                                      "year": "2026"})

            # 2) точки ушли в календарь — ввод потерян, но fill_date НЕ падает:
            #    правильность потом проверит validate_chunk_file по файлу
            pg2 = FakePG()
            cfg["date_to"] = {"x": 650, "x_right": 720, "y": 100}
            auto.fill_date(pg2, cfg, "date_to", "по", date(2026, 7, 2))
            self.assertEqual(pg2.seg["day"], "28")
        finally:
            auto.get_clipboard_text = orig_get
            if orig_windll is None:
                del auto.ctypes.windll
            else:
                auto.ctypes.windll = orig_windll

    def test_fill_date_retries_after_corrupted_digits(self):
        # Реальный случай 23.12.2026: «по» перечиталась как 20.09.2026
        # вместо 02.09.2026 (гонка фокуса на вводе). Тот же способ
        # (двойной клик+печать) должен повториться и поставить верно;
        # одиночный клик виджет, как настоящий, игнорирует.
        class FakePG:
            def __init__(self):
                self.seg = {"day": "28", "month": "02", "year": "2026"}
                self.focused = False
                self.current = None
                self._last_click = None
                self.corrupt = True

            def click(self, x, y):
                pos = (x, y)
                if pos == self._last_click:  # только двойной клик фокусирует
                    self.focused = True
                    self.current = ("day" if x < 570 else
                                    "month" if x < 605 else "year")
                self._last_click = pos

            def hotkey(self, *keys):
                pass

            def write(self, text, interval=0.0):
                if not self.focused or not self.current:
                    return
                digits = "".join(c for c in text if c.isdigit())
                if self.corrupt and len(digits) >= 2:
                    digits = digits[1] + digits[0] + digits[2:]
                    self.corrupt = False
                if len(digits) >= 8 and self.current == "day":
                    self.seg["day"] = digits[0:2]
                    self.seg["month"] = digits[2:4]
                    self.seg["year"] = digits[4:8]
                elif digits:
                    self.seg[self.current] = digits

            def press(self, key):
                if key == "tab":
                    self.focused = False

        def fake_read(pg_, cfg_, key_):
            s = pg_.seg
            try:
                return date(int(s["year"]), int(s["month"]), int(s["day"]))
            except Exception:
                return None

        cfg = dict(auto.DEFAULT_CONFIG)
        cfg["date_to"] = {"x": 550, "x_right": 650, "y": 100}
        orig_get = auto.get_clipboard_text
        orig_read = auto.read_date_field
        orig_windll = getattr(auto.ctypes, "windll", None)
        try:
            auto.ctypes.windll = object()
            auto.get_clipboard_text = lambda: ""
            auto.read_date_field = fake_read
            pg = FakePG()
            auto.fill_date(pg, cfg, "date_to", "по", date(2026, 9, 2))
            self.assertEqual(pg.seg, {"day": "02", "month": "09",
                                      "year": "2026"})
        finally:
            auto.get_clipboard_text = orig_get
            auto.read_date_field = orig_read
            if orig_windll is None:
                del auto.ctypes.windll
            else:
                auto.ctypes.windll = orig_windll

    def test_calendar_cell_point_math(self):
        # Опорная сетка: «1» июля 2026 в (500,300), шаг 40x38. 1 июля 2026 — ср.
        cfg = {
            "date_from_cal": {"x": 400, "y": 100},
            "date_to_cal": {"x": 600, "y": 100},
            "calendar": {"cell1": {"x": 500, "y": 300}, "dx": 40, "dy": 38},
        }
        cell = auto.calendar_cell_point
        self.assertEqual(cell(cfg, "date_to", date(2026, 7, 1)), (500, 300))
        self.assertEqual(cell(cfg, "date_to", date(2026, 7, 2)), (540, 300))
        self.assertEqual(cell(cfg, "date_to", date(2026, 7, 31)), (580, 452))
        self.assertEqual(cell(cfg, "date_to", date(2026, 8, 1)), (620, 300))
        # календарь поля «с» сдвинут на разницу кнопок (400-600 = -200)
        self.assertEqual(cell(cfg, "date_from", date(2026, 7, 2)), (340, 300))

    def test_fill_date_calendar_closed_loop_corrects_click(self):
        # Клик по ячейке календаря лёг мимо (04.07 -> 20.07): замкнутый цикл
        # перечитывает поле через UIA и сдвигает клик на разницу клеток
        # predicted(04.07)-predicted(20.07) = (+200,-114), повтор попадает.
        class FakePG:
            def __init__(self):
                self.written = []
                self.clicks = []
            def click(self, x, y):
                self.clicks.append((x, y))
            def write(self, text, interval=0.0):
                self.written.append(text)
            def press(self, key):
                pass
            def hotkey(self, *keys):
                pass

        cfg = dict(auto.DEFAULT_CONFIG)
        cfg["date_to"] = {"x": 550, "x_right": 650, "y": 100}
        cfg["date_to_cal"] = {"x": 680, "y": 100}
        cfg["date_from_cal"] = {"x": 400, "y": 100}
        cfg["calendar"] = {"cell1": {"x": 500, "y": 300}, "dx": 40, "dy": 38}
        orig = (auto.try_set_date_via_uia, auto.read_date_via_uia,
                auto.popup_looks_open)
        # предпроверка: 20.07; dblclick x3: 20.07; календарь: пречтение
        # месяца 20.07, попытка1 20.07 (мимо), пречтение 04.07,
        # попытка2 со сдвигом 04.07; снаружи: 04.07
        reads = iter([date(2026, 7, 20)] * 6
                     + [date(2026, 7, 4)] * 3)
        try:
            auto.try_set_date_via_uia = lambda *a: False
            auto.read_date_via_uia = lambda cfg_, key_: next(reads)
            auto.popup_looks_open = lambda pg_, cfg_, key_: False
            pg = FakePG()
            auto.fill_date(pg, cfg, "date_to", "по", date(2026, 7, 4))
            self.assertIn((620, 300), pg.clicks)   # предсказанная ячейка 04.07
            self.assertIn((820, 186), pg.clicks)   # скорректированная
        finally:
            (auto.try_set_date_via_uia, auto.read_date_via_uia,
             auto.popup_looks_open) = orig

    def test_cell_shift_math(self):
        cfg = {
            "date_from_cal": {"x": 400, "y": 100},
            "date_to_cal": {"x": 600, "y": 100},
            "calendar": {"cell1": {"x": 500, "y": 300}, "dx": 40, "dy": 38},
        }
        # 04.07 (620,300) минус 20.07 (420,414) = (+200,-114)
        self.assertEqual(
            auto._cell_shift(cfg, "date_to", date(2026, 7, 4),
                             date(2026, 7, 20)), (200, -114))
        self.assertEqual(
            auto._cell_shift(cfg, "date_to", date(2026, 7, 4),
                             date(2026, 7, 4)), (0, 0))
        # другой месяц — не сдвиг по сетке, а навигация стрелкой
        self.assertIsNone(
            auto._cell_shift(cfg, "date_to", date(2026, 7, 4),
                             date(2026, 8, 20)))

    def test_fill_date_wrong_value_every_time_fails_fast(self):
        # Поле стабильно читается, но значение не то: остановка с ошибкой
        # ДО нажатия «Сформировать», а не молчаливая выгрузка чужого периода.
        class FakePG:
            def click(self, x, y):
                pass
            def write(self, text, interval=0.0):
                pass
            def press(self, key):
                pass
            def hotkey(self, *keys):
                pass

        cfg = dict(auto.DEFAULT_CONFIG)
        cfg["date_to"] = {"x": 550, "x_right": 650, "y": 100}
        cfg["date_to_cal"] = {"x": 680, "y": 100}
        cfg["date_from_cal"] = {"x": 400, "y": 100}
        cfg["calendar"] = {"cell1": {"x": 500, "y": 300}, "dx": 40, "dy": 38}
        orig = (auto.try_set_date_via_uia, auto.read_date_via_uia,
                auto.popup_looks_open)
        try:
            auto.try_set_date_via_uia = lambda *a: False
            auto.read_date_via_uia = lambda cfg_, key_: date(2026, 7, 20)
            auto.popup_looks_open = lambda pg_, cfg_, key_: False
            with self.assertRaises(RuntimeError) as cm:
                auto.fill_date(FakePG(), cfg, "date_to", "по", date(2026, 7, 4))
            self.assertIn("04.07.2026", str(cm.exception))
            self.assertIn("20.07.2026", str(cm.exception))
        finally:
            (auto.try_set_date_via_uia, auto.read_date_via_uia,
             auto.popup_looks_open) = orig

    def test_parse_field_date_and_uia_degrade(self):
        self.assertEqual(auto._parse_field_date("04.07.2026"), date(2026, 7, 4))
        self.assertEqual(auto._parse_field_date("  31.12.2026 "),
                         date(2026, 12, 31))
        self.assertIsNone(auto._parse_field_date("2026-07-04"))
        self.assertIsNone(auto._parse_field_date("99.99.2026"))
        self.assertIsNone(auto._parse_field_date(None))
        cfg = {"date_to": {"x": 10, "y": 10}}
        self.assertIsNone(auto.read_date_via_uia(cfg, "date_to"))
        self.assertFalse(auto.try_set_date_via_uia(cfg, "date_to",
                                                   date(2026, 7, 4)))

    def test_paste_text_fallback_and_clipboard_api_on_linux(self):
        # Вне Windows буфер недоступен: set/get возвращают False/None без падений,
        # paste_text уходит в печать с клавиатуры (ASCII-пути при этом целы).
        if auto.set_clipboard_text("probe"):
            self.skipTest("на этой машине буфер обмена работает — fallback не нужен")
        self.assertFalse(auto.set_clipboard_text("abc"))
        self.assertIsNone(auto.get_clipboard_text())

        class FakePG:
            def __init__(self):
                self.written = []
                self.hotkeys = []
            def hotkey(self, *keys):
                self.hotkeys.append(keys)
            def write(self, text, interval=0.0):
                self.written.append(text)

        pg = FakePG()
        ok = auto.paste_text(pg, r"C:\mango\raw\mango_2026-07-01_2026-07-02.csv")
        self.assertFalse(ok)  # буфера нет -> fallback-печать
        self.assertEqual(pg.written, [r"C:\mango\raw\mango_2026-07-01_2026-07-02.csv"])

    def test_uia_helpers_degrade_safely(self):
        # Без pywinauto/доступного окна: кнопка не нажимается, детект диалога
        # возвращает None (неизвестно) — вызывающий код уходит в fallback-клики.
        self.assertIn(auto.try_click_start_export_pywinauto(), (True, False))
        self.assertIn(auto.save_dialog_present(), (True, False, None))
        self.assertIn(auto.export_dialog_present(), (True, False, None))

    def test_filename_field_ok_and_uia_setter_degrades(self):
        from pathlib import Path as P
        target = P(r"C:\mango\raw\mango_2026-07-01_2026-07-02.csv")
        self.assertTrue(auto._filename_field_ok(str(target), target))
        self.assertTrue(auto._filename_field_ok(target.name, target))
        self.assertFalse(auto._filename_field_ok(
            "История_вызовов_22_12_2026_19_06.csv", target))  # имя по умолчанию от Mango
        self.assertFalse(auto._filename_field_ok("", target))
        self.assertFalse(auto._filename_field_ok(None, target))
        # без pywinauto/окна — честный False, вызывающий код уйдёт в вставку
        self.assertIsInstance(auto.try_set_save_filename_pywinauto("x.csv"), bool)

    def test_pixel_diff(self):
        self.assertEqual(auto._pixel_diff((240, 120, 30), (255, 255, 255)), 225)
        self.assertEqual(auto._pixel_diff((10, 10, 10), (12, 9, 11)), 2)
        self.assertEqual(auto._pixel_diff(None, (0, 0, 0)), 0)
        self.assertEqual(auto._pixel_diff((0, 0, 0, 255), (0, 0, 0)), 0)

    def test_pixels_changed(self):
        a = [(240, 120, 30)] * 7
        self.assertFalse(auto._pixels_changed(a, [(240, 120, 30)] * 7))
        b = [(240, 120, 30)] * 3 + [(10, 10, 10)] + [(240, 120, 30)] * 3
        self.assertTrue(auto._pixels_changed(a, b))
        self.assertFalse(auto._pixels_changed(a, [(240, 120, 30)] * 3))
        self.assertFalse(auto._pixels_changed([], []))
        self.assertFalse(auto._pixels_changed(None, a))

    def test_find_and_adopt_fresh_csv(self):
        import os
        import tempfile
        import time
        from pathlib import Path as _P
        with tempfile.TemporaryDirectory() as td:
            root = _P(td)
            old = root / "История_вызовов_01_01_2026_10_00.csv"
            old.write_bytes(b"old")
            sub = root / "Mango Office"
            sub.mkdir()
            new = sub / "История_вызовов_22_12_2026_21_00.csv"
            new.write_bytes(b"newdata")
            now = time.time()
            os.utime(old, (now - 3600, now - 3600))
            os.utime(new, (now, now))
            found = auto.find_fresh_mango_csv(now - 60, roots=[root])
            self.assertEqual(found, new)
            target = root / "raw" / "mango_2026-07-01_2026-07-02.csv"
            self.assertTrue(auto.adopt_fresh_csv(target, now - 60,
                                                 roots=[root]))
            self.assertEqual(target.read_bytes(), b"newdata")
            self.assertFalse(new.exists())
            # остался только старый файл — его не подхватываем
            self.assertIsNone(auto.find_fresh_mango_csv(now - 60,
                                                        roots=[root]))

    def test_adopt_tier2_any_csv(self):
        import os
        import tempfile
        import time
        from pathlib import Path as _P
        with tempfile.TemporaryDirectory() as td:
            root = _P(td)
            raw = root / "raw"
            raw.mkdir()
            ours = raw / "mango_2026-07-01_2026-07-02.csv"
            ours.write_bytes(b"ours")
            other = root / "somewhere"
            other.mkdir()
            fresh = other / "export_result.csv"
            fresh.write_bytes(b"data!")
            now = time.time()
            os.utime(ours, (now, now))
            os.utime(fresh, (now, now))
            target = raw / "mango_2026-07-03_2026-07-04.csv"
            self.assertTrue(auto.adopt_fresh_csv(target, now - 60,
                                                 roots=[root]))
            self.assertEqual(target.read_bytes(), b"data!")
            self.assertTrue(ours.exists())  # наш файл в raw/ не тронут
            self.assertFalse(fresh.exists())

    def test_foreground_is_save_dialog(self):
        orig = auto._foreground_title_class
        try:
            auto._foreground_title_class = lambda: ("Сохранение", "#32770")
            self.assertTrue(auto._foreground_is_save_dialog())
            auto._foreground_title_class = lambda: ("Экспорт", "Qt5QWindowIcon")
            self.assertFalse(auto._foreground_is_save_dialog())
            auto._foreground_title_class = lambda: ("Ошибка", "#32770")
            self.assertTrue(auto._foreground_is_save_dialog())
            auto._foreground_title_class = lambda: ("", "")
            self.assertFalse(auto._foreground_is_save_dialog())
        finally:
            auto._foreground_title_class = orig

    def test_bring_save_dialog_front_safe(self):
        # Без Win32/core окон — просто False, без падений.
        self.assertFalse(auto._bring_save_dialog_front(object()))

    def test_close_export_after_chunk(self):
        class _PG:
            def __init__(self):
                self.clicks = []

            def click(self, x, y):
                self.clicks.append((x, y))

        pg = _PG()
        # Точки нет (старая калибровка) — шаг пропущен, кликов нет.
        self.assertFalse(auto._close_export_after_chunk(pg, {}))
        self.assertEqual(pg.clicks, [])
        # Точка задана (абсолютная) — клик по крестику.
        cfg = {"btn_close_export": {"x": 123, "y": 45}}
        self.assertTrue(auto._close_export_after_chunk(pg, cfg))
        self.assertEqual(pg.clicks, [(123, 45)])

    def test_export_dialog_open_via_foreground(self):
        orig_fg = auto._foreground_title_class
        orig_present = auto.export_dialog_present
        try:
            auto._foreground_title_class = lambda: ("Экспорт", "Qt5QWindowIcon")
            auto.export_dialog_present = lambda: False
            self.assertTrue(auto._export_dialog_open())
            auto._foreground_title_class = lambda: ("Контакт-центр", "Qt")
            self.assertFalse(auto._export_dialog_open())
            auto.export_dialog_present = lambda: True
            self.assertTrue(auto._export_dialog_open())
        finally:
            auto._foreground_title_class = orig_fg
            auto.export_dialog_present = orig_present

    def test_foreground_helpers_safe_without_win32(self):
        title, cls = auto._foreground_title_class()
        self.assertIsInstance(title, str)
        self.assertIsInstance(cls, str)
        self.assertIn(auto._save_dialog_likely_open(), (True, False))

    def test_parse_only_days_and_chunks(self):
        days = auto.parse_only_days("2026-09-28, 2026-09-02,2026-09-28")
        self.assertEqual(days, [date(2026, 9, 2), date(2026, 9, 28)])
        self.assertEqual(
            auto.chunks_for_period(date(2026, 9, 1), date(2026, 10, 31), 2,
                                   days),
            [(date(2026, 9, 2), date(2026, 9, 2)),
             (date(2026, 9, 28), date(2026, 9, 28))])
        self.assertEqual(auto.parse_only_days(""), [])
        with self.assertRaises(ValueError):
            auto.parse_only_days("02.09.2026")

    def test_close_leftover_no_uia(self):
        self.assertFalse(auto.close_leftover_dialogs(object()))

    def test_close_leftover_with_stub_window(self):
        wins = []

        class _Win:
            def __init__(self, title):
                self._title = title
                self.closed = False

            def window_text(self):
                return self._title

            def close(self):
                self.closed = True
                wins.remove(self)

        class _PG:
            def press(self, key):
                pass

        win = _Win("Экспорт")
        wins.append(win)
        orig = auto._uia_windows
        auto._uia_windows = lambda: list(wins)
        try:
            self.assertEqual(auto._top_level_titles(), {"Экспорт"})
            self.assertTrue(auto.close_leftover_dialogs(_PG()))
            self.assertTrue(win.closed)
            self.assertEqual(auto._top_level_titles(), set())
        finally:
            auto._uia_windows = orig

    def test_tee_stream(self):
        import io
        a, b = io.StringIO(), io.StringIO()
        tee = auto._TeeStream(a, b)
        tee.write("привет\n")
        tee.flush()
        self.assertEqual(a.getvalue(), "привет\n")
        self.assertEqual(b.getvalue(), "привет\n")

    def test_assemble_section_date(self):
        self.assertEqual(auto._assemble_section_date(["03", "07", "2026"]),
                         date(2026, 7, 3))
        self.assertEqual(auto._assemble_section_date(["3", "7", "2026"]),
                         date(2026, 7, 3))
        self.assertIsNone(auto._assemble_section_date(["03", "07"]))
        self.assertIsNone(auto._assemble_section_date(["99", "07", "2026"]))
        self.assertIsNone(auto._assemble_section_date(["2026", "07", "03"]))
        self.assertIsNone(auto._assemble_section_date([]))

    def test_crop_diff_mean(self):
        class FakeImg:
            def __init__(self, data):
                self._data = data
            def tobytes(self):
                return self._data

        a = FakeImg(bytes([0, 0, 0, 255]))
        self.assertEqual(auto._crop_diff_mean(a, FakeImg(bytes([0, 0, 0, 255]))),
                         0.0)
        self.assertEqual(auto._crop_diff_mean(a, FakeImg(bytes([10, 10, 10, 255]))),
                         7.5)
        self.assertEqual(auto._crop_diff_mean(a, FakeImg(bytes([0]))),
                         float("inf"))
        self.assertIsNone(auto._crop_diff_mean(None, a))
        self.assertIsNone(auto._crop_diff_mean(a, None))

    def test_uia_sections_degrade(self):
        cfg = {"date_to": {"x": 550, "x_right": 650, "y": 100}}
        self.assertIsNone(auto.read_date_via_uia_sections(cfg, "date_to"))
        self.assertFalse(auto.try_set_date_via_uia_sections(
            cfg, "date_to", date(2026, 7, 4)))

    def test_probe_date_without_calibration_points(self):
        # Без точек полей: быстрый отказ кодом 2, без импорта pyautogui и кликов.
        self.assertEqual(auto.probe_date({}), 2)
        self.assertEqual(auto.probe_date({"date_from": {"x": 1, "y": 2}}), 2)

    def test_uia_date_field_is_spinner_not_edit(self):
        # Реальный Mango (Qt): поле даты в UIA — Spinner с текстом даты
        # целиком. Поиск только по Edit его не находил (все чтения — None).
        class FakeRect:
            left, top, right, bottom = 100, 40, 280, 72
            def width(self):
                return self.right - self.left
            def height(self):
                return self.bottom - self.top

        class FakeInfo:
            control_type = "Spinner"

        class FakeSpinner:
            element_info = FakeInfo()
            def rectangle(self):
                return FakeRect()
            def window_text(self):
                return "03.07.2026"

        spinner = FakeSpinner()

        class FakeWin:
            def descendants(self, control_type=None):
                if control_type is None:
                    return [spinner]
                types = (control_type if isinstance(control_type, (list, tuple))
                         else [control_type])
                return [spinner] if "Spinner" in types else []

        orig = auto._uia_mango_main_window
        try:
            auto._uia_mango_main_window = lambda: FakeWin()
            el, parsed = auto._uia_date_edit_at(150, 55)
            self.assertIs(el, spinner)
            self.assertEqual(parsed, date(2026, 7, 3))
            cfg = {"date_from": {"x": 150, "y": 55}}
            self.assertEqual(auto.read_date_via_uia(cfg, "date_from"),
                             date(2026, 7, 3))
            self.assertEqual(auto._uia_date_edit_at(900, 900), (None, None))
        finally:
            auto._uia_mango_main_window = orig

    def test_try_set_date_via_uia_falls_back_to_typing(self):
        # Qt-пир может молча игнорировать set_edit_text: тогда try_set
        # обязан напечатать дату в элемент и перечитать результат.
        class FakeRect:
            left, top, right, bottom = 100, 40, 280, 72
            def width(self):
                return self.right - self.left
            def height(self):
                return self.bottom - self.top

        class FakeInfo:
            control_type = "Spinner"

        class FakeSpinner:
            element_info = FakeInfo()
            def __init__(self):
                self._text = "07.07.2026"
                self._buf = ""
            def rectangle(self):
                return FakeRect()
            def window_text(self):
                return self._text
            def set_focus(self):
                pass
            def click_input(self):
                pass
            def set_edit_text(self, _text):
                pass  # молча ничего не делает — как настоящий Qt-пир
            def type_keys(self, keys):
                if keys == "^a":
                    self._buf = ""
                elif keys == "{Tab}":
                    if len(self._buf) == 8 and self._buf.isdigit():
                        self._text = (f"{self._buf[0:2]}.{self._buf[2:4]}"
                                      f".{self._buf[4:8]}")
                    else:
                        self._text = self._buf or self._text
                else:
                    self._buf = keys

        spinner = FakeSpinner()

        class FakeWin:
            def descendants(self, control_type=None):
                if control_type is None:
                    return [spinner]
                types = (control_type if isinstance(control_type, (list, tuple))
                         else [control_type])
                return [spinner] if "Spinner" in types else []

        orig = auto._uia_mango_main_window
        try:
            auto._uia_mango_main_window = lambda: FakeWin()
            cfg = {"date_from": {"x": 150, "y": 55}}
            self.assertTrue(auto.try_set_date_via_uia(
                cfg, "date_from", date(2026, 7, 3)))
            self.assertEqual(spinner._text, "03.07.2026")
        finally:
            auto._uia_mango_main_window = orig

    def test_activate_mango_window_degrades_without_window(self):
        self.assertFalse(auto.activate_mango_window())
        self.assertIn(auto._foreground_hwnd(), (None, 0)) if \
            not hasattr(auto.ctypes, "windll") else None
        self.assertEqual(auto._window_title(None), "")

    def test_validate_chunk_file_accepts_in_range_and_rejects_outside(self):
        with tempfile.TemporaryDirectory() as tmp:
            good = Path(tmp) / "good.csv"
            write_chunk(good, [row("01.07.2026 10:00"), row("02.07.2026 11:00")])
            n, lo, hi = auto.validate_chunk_file(good, date(2026, 7, 1),
                                                 date(2026, 7, 2))
            self.assertEqual((n, lo.day, hi.day), (2, 1, 2))

            bad = Path(tmp) / "bad.csv"   # дата «по» не ввелась: в файле весь месяц
            write_chunk(bad, [row("01.07.2026 10:00"), row("31.07.2026 10:00")])
            with self.assertRaises(RuntimeError):
                auto.validate_chunk_file(bad, date(2026, 7, 1), date(2026, 7, 2))
            # битый файл переименован, чтобы resume не принял его за готовый
            self.assertFalse(bad.exists())
            self.assertTrue(Path(str(bad) + ".bad-period").exists())

            # сбой «дата по = дате с»: в файле только первый день кусочка
            single = Path(tmp) / "single.csv"
            write_chunk(single, [row("01.07.2026 10:00")])
            with self.assertRaises(RuntimeError):
                auto.validate_chunk_file(single, date(2026, 7, 1),
                                         date(2026, 7, 2))
            self.assertTrue(Path(str(single) + ".bad-period").exists())

    def test_validate_chunk_file_rejects_mango_1000_cap(self):
        # Ровно 1000 строк = Mango обрезал выгрузку, кусочек неполный,
        # хотя все даты внутри периода (хвост второго дня потерян).
        with tempfile.TemporaryDirectory() as tmp:
            capped = Path(tmp) / "capped.csv"
            rows = [row("01.07.2026 10:00") if i % 2 == 0
                    else row("02.07.2026 11:00") for i in range(1000)]
            write_chunk(capped, rows)
            with self.assertRaises(RuntimeError):
                auto.validate_chunk_file(capped, date(2026, 7, 1),
                                         date(2026, 7, 2))
            self.assertFalse(capped.exists())
            self.assertTrue(Path(str(capped) + ".bad-period").exists())
            # 999 строк — под лимитом, проверка периода работает как раньше
            ok = Path(tmp) / "ok.csv"
            write_chunk(ok, rows[:999])
            n, lo, hi = auto.validate_chunk_file(ok, date(2026, 7, 1),
                                                 date(2026, 7, 2))
            self.assertEqual(n, 999)

    def test_run_export_without_calibration_returns_2(self):
        # Без точек в конфиге — понятный код 2, а не трейсбек и не pyautogui.
        import tempfile
        from pathlib import Path as P
        with tempfile.TemporaryDirectory() as tmp:
            code = auto.run_export(
                dict(auto.DEFAULT_CONFIG),
                date(2026, 7, 1), date(2026, 7, 2), 2,
                P(tmp) / "raw", P(tmp) / "merged")
        self.assertEqual(code, 2)


class MergeCsvTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.raw = Path(self.tmp.name) / "raw"
        self.raw.mkdir()

    def tearDown(self):
        self.tmp.cleanup()

    def test_merge_months_dedup_sort_and_missing_days(self):
        quoted = 'ул. Ленина; д. 5\nкв. 1'  # разделитель и перенос внутри поля
        rows1 = [
            row("05.07.2026 09:00", "79150000002"),
            row("05.07.2026 08:50", "79150000001", extra=quoted),
            row("07.07.2026 10:00", "79150000003"),
        ]
        rows2 = [  # второй кусочек: дубль + август
            row("05.07.2026 08:50", "79150000001", extra=quoted),
            row("01.08.2026 09:15", "79150000004"),
        ]
        write_chunk(self.raw / "История_вызовов_05_07_2026_18_08.csv", rows1)
        write_chunk(self.raw / "История_вызовов_07_07_2026_18_09.csv", rows2)

        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)

        july = self.raw / "merged" / "История_вызовов_2026-07.csv"
        august = self.raw / "merged" / "История_вызовов_2026-08.csv"
        self.assertTrue(july.exists() and august.exists())

        header, jrows = read_out(july)
        self.assertEqual(header, HEADER)          # заголовок ровно один
        self.assertEqual(len(jrows), 3)           # дубль убран
        self.assertEqual(stats["duplicates_skipped"], 1)
        self.assertEqual(jrows[0][2], "05.07.2026 08:50")    # сортировка
        self.assertEqual(jrows[1][2], "05.07.2026 09:00")
        self.assertEqual(jrows[0][9], quoted)     # кавычки/перенос целы
        _, arows = read_out(august)
        self.assertEqual(len(arows), 1)

        # 06.07 внутри периода есть только 05 и 07 -> день отмечен пропущенным
        self.assertEqual(stats["months"]["2026-07"]["missing_days"],
                         ["2026-07-06"])
        self.assertEqual(stats["months"]["2026-08"]["rows"], 1)

    def test_dedup_by_unique_id_even_if_row_differs(self):
        header = HEADER + ["Уникальный идентификатор", "Комментарий"]
        r1 = row("05.07.2026 08:50", "79150000001") + ["11111111111", "первый"]
        # Тот же звонок из другой выгрузки: ID тот же, строка уже другая
        # (комментарий правили) — дубль должен убрать дедуп по ID.
        r2 = row("05.07.2026 08:50", "79150000001") + ["11111111111", "правили"]
        # Другой звонок при тех же прочих полях — не дубль.
        r3 = row("05.07.2026 08:50", "79150000001") + ["22222222222", "первый"]
        write_chunk(self.raw / "a.csv", [r1], header=header)
        write_chunk(self.raw / "b.csv", [r2, r3], header=header)

        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)

        _, rows = read_out(self.raw / "merged" / "История_вызовов_2026-07.csv")
        self.assertEqual(len(rows), 2)
        self.assertEqual(stats["duplicates_skipped"], 1)
        self.assertEqual(rows[0][10], "11111111111")
        self.assertEqual(rows[0][-1], "первый")   # осталась первая версия
        self.assertEqual(rows[1][10], "22222222222")

    def test_mango_named_chunks_are_not_treated_as_outputs(self):
        # Чанки автоэкспорта mango_2026-07-05_2026-07-06.csv тоже заканчиваются
        # на «_2026-07-06.csv» — их нельзя путать с нашими выходными файлами,
        # иначе папка с чанками молча «не находится».
        write_chunk(self.raw / "mango_2026-07-05_2026-07-06.csv",
                    [row("05.07.2026 08:50", "79150000001")])
        # Наш прошлый результат в той же папке — пропускаем.
        write_chunk(self.raw / "История_вызовов_2026-07.csv",
                    [row("05.07.2026 09:00", "79150000002")])
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        self.assertEqual(len(stats["files"]), 1)
        self.assertEqual(stats["months"]["2026-07"]["rows"], 1)

    def test_excel_style_dates_grouped(self):
        write_chunk(self.raw / "excel.csv",
                    [row("05.08.2026 8:05", "79150000009")])
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        self.assertEqual(stats["months"]["2026-08"]["rows"], 1)

    def test_header_reordered_between_files(self):
        order = list(reversed(range(len(HEADER))))
        shuffled_header = [HEADER[i] for i in order]
        base = row("05.07.2026 08:50", "79150000001")
        shuffled = [base[i] for i in order]
        write_chunk(self.raw / "a.csv", [base])
        write_chunk(self.raw / "b.csv", [shuffled], header=shuffled_header)
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        _, rows = read_out(self.raw / "merged" / "История_вызовов_2026-07.csv")
        self.assertEqual(rows, [base])  # значения легли по именам столбцов

    def test_idempotent_rerun_with_out_inside_source(self):
        write_chunk(self.raw / "a.csv", [row("05.07.2026 08:50")])
        merge_csv.merge_folder(self.raw, log=lambda *a: None)
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        self.assertEqual(stats["total_rows"], 1)  # merged/ не пересчитывается

    def test_idempotent_rerun_with_out_equal_source(self):
        write_chunk(self.raw / "a.csv", [row("05.07.2026 08:50")])
        merge_csv.merge_folder(self.raw, out_dir=self.raw, log=lambda *a: None)
        stats = merge_csv.merge_folder(self.raw, out_dir=self.raw,
                                       log=lambda *a: None)
        self.assertEqual(stats["total_rows"], 1)

    def test_unknown_date_goes_to_separate_file(self):
        write_chunk(self.raw / "a.csv",
                    [row("05.07.2026 08:50"), row("???", "79150000007")])
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        self.assertEqual(stats["unknown_rows"], 1)
        self.assertTrue(
            (self.raw / "merged" / "История_вызовов_без_даты.csv").exists())

    def test_empty_and_header_only_files_tolerated(self):
        (self.raw / "empty.csv").write_bytes(b"")
        write_chunk(self.raw / "header_only.csv", [])
        write_chunk(self.raw / "a.csv", [row("05.07.2026 08:50")])
        stats = merge_csv.merge_folder(self.raw, log=lambda *a: None)
        self.assertEqual(stats["total_rows"], 1)


class WaitHelpersTest(unittest.TestCase):
    """Поллинги вместо слепых пауз: мгновенный успех — без единого сна."""

    def _patched_sleep(self):
        sleeps = []
        orig = auto.time.sleep
        auto.time.sleep = lambda s: sleeps.append(s)
        self.addCleanup(lambda: setattr(auto.time, "sleep", orig))
        return sleeps

    def test_wait_until_immediate_success_without_sleep(self):
        sleeps = self._patched_sleep()
        calls = []

        def pred():
            calls.append(1)
            return True

        self.assertTrue(auto._wait_until(pred, 3.0, 0.25))
        self.assertEqual(len(calls), 1)   # как мгновенное окно «Экспорт»
        self.assertEqual(sleeps, [])

    def test_wait_until_polls_until_true(self):
        self._patched_sleep()
        seq = iter([False, False, True])
        self.assertTrue(auto._wait_until(lambda: next(seq), 3.0, 0.25))

    def test_wait_until_timeout_returns_false(self):
        self._patched_sleep()
        self.assertFalse(auto._wait_until(lambda: False, 0.9, 0.3))

    def test_wait_table_formed_waits_for_stable_image(self):
        sleeps = self._patched_sleep()

        class Img:
            size = (100, 100)

            def __init__(self, data):
                self._data = data

            def crop(self, box):
                return self

            def tobytes(self):
                return self._data

        imgs = iter([(Img(b"a"), None), (Img(b"b"), None), (Img(b"b"), None)])
        orig_img = auto._window_image
        auto._window_image = lambda: next(imgs)
        self.addCleanup(lambda: setattr(auto, "_window_image", orig_img))

        self.assertTrue(auto._wait_table_formed(10))
        self.assertEqual(sleeps[0], 2.0)  # минимум — время на запрос Mango

    def test_wait_table_formed_fallback_without_image(self):
        sleeps = self._patched_sleep()
        orig_img = auto._window_image
        auto._window_image = lambda: (None, None)
        self.addCleanup(lambda: setattr(auto, "_window_image", orig_img))

        self.assertFalse(auto._wait_table_formed(10))
        # Нет снимка окна — старое поведение: суммарно те же 10 сек.
        self.assertAlmostEqual(sum(sleeps), 10.0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
