#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Склейка выгрузок «Истории вызовов» Mango Office в один файл на месяц.

Зачем: Mango не отдаёт отчёты за длинный период (ошибка при формировании),
поэтому выгрузка делается кусочками по 2 дня. Этот скрипт берёт все сырые CSV
из папки, один раз пишет заголовок, сортирует строки по дате звонка, убирает
полные дубли (если периоды кусочков пересеклись) и раскладывает результат по
файлам вида «История_вызовов_2026-07.csv» — по одному на месяц.

ВАЖНО: работать нужно с СЫРЫМИ файлами Mango (Windows-1251, разделитель «;»),
а не с файлами, которые открывали/сохраняли в Excel: Excel при сохранении
переформатирует даты и длительности, а номера из длинных ID превращает в
научную нотацию (2,72E+10) — данные при этом теряются безвозвратно.

Использование:
    python merge_csv.py                      # ./ -> ./merged
    python merge_csv.py C:\\mango\\raw       # папка с выгрузками
    python merge_csv.py raw --out merged
    python merge_csv.py raw --watch          # следить за папкой и пересобирать
    python merge_csv.py file1.csv file2.csv  # явный список файлов

Кодировка результата по умолчанию Windows-1251 — такой CSV открывается в
русском Excel двойным кликом без мастера импорта. Для Google Sheets:
    python merge_csv.py raw --encoding utf-8
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import time
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

# Поддерживаемые форматы столбца «Поступил в компанию».
# Сырой экспорт Mango: 05.07.2026 08:50 (без секунд).
# Файлы, однажды сохранённые Excel: 01.07.2026 8:30 — тоже понимаем.
DATE_FORMATS = [
    "%d.%m.%Y %H:%M:%S.%f",
    "%d.%m.%Y %H:%M:%S",
    "%d.%m.%Y %H:%M",
    "%d.%m.%Y",
    "%Y-%m-%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y-%m-%d",
]

# Наши же выходные файлы (История_вызовов_2026-07.csv) нельзя скармливать
# скрипту повторно, если merged лежит в той же папке, что и сырьё.
OUTPUT_FILE_RE = re.compile(r"^История_вызовов_\d{4}-\d{2}(-\d{2})?\.csv$",
                            re.IGNORECASE)
UNKNOWN_FILE_SUFFIX = "без_даты"


def parse_dt(value):
    """Строку даты -> datetime или None, если распарсить не удалось."""
    if value is None:
        return None
    text = str(value).strip().strip('"')
    if not text:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def decode_bytes(data: bytes) -> tuple[str, str]:
    """Определить кодировку выгрузки Mango. Возвращает (текст, кодировка)."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16"), "utf-16"
    try:
        return data.decode("utf-8-sig"), "utf-8-sig"
    except UnicodeDecodeError:
        # Windows-1251: так по умолчанию экспортирует Mango.
        return data.decode("cp1251"), "cp1251"


def detect_delimiter(first_line: str) -> str:
    """Разделитель определяем по первой строке (обычно заголовок)."""
    counts = {d: first_line.count(d) for d in (";", ",", "\t")}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else ";"


def normalize_header(name: str) -> str:
    """Нормализация заголовка для сопоставления столбцов между файлами."""
    return " ".join(str(name).strip().split()).lower().replace("ё", "е")


def find_date_column(header) -> int:
    """Индекс столбца с датой звонка («Поступил в компанию»)."""
    normalized = [normalize_header(h) for h in header]
    for i, name in enumerate(normalized):
        if "поступил в компанию" in name:
            return i
    for i, name in enumerate(normalized):
        if "поступил" in name:
            return i
    # Fallback: у Mango это 3-й столбец (A=Направление, B=Запись, C=Поступил…)
    return 2 if len(header) > 2 else 0


def find_id_column(header) -> int | None:
    """Индекс столбца «Уникальный идентификатор» или None."""
    for i, name in enumerate(header):
        if "уникальный идентификатор" in normalize_header(name):
            return i
    return None


def read_csv_file(path: Path):
    """
    Прочитать сырой CSV Mango. Возвращает (header, rows, info) или
    (None, [], info) для пустого файла. info: encoding/delimiter.
    """
    data = path.read_bytes()
    info = {"encoding": "?", "delimiter": ";"}
    if not data.strip():
        return None, [], info
    text, encoding = decode_bytes(data)
    info["encoding"] = encoding
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if not lines:
        return None, [], info
    delimiter = detect_delimiter(lines[0])
    info["delimiter"] = delimiter
    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [row for row in reader if any(cell.strip() for cell in row)]
    if not rows:
        return None, [], info
    return rows[0], rows[1:], info


def is_output_file(path: Path, out_dir: Path | None = None) -> bool:
    """
    True, если файл — уже собранный нами результат, его не трогаем.
    Сырые имена Mango — История_вызовов_22_12_2026_18_08.csv (нижние
    подчёркивания), наши выходные — История_вызовов_2026-07.csv, поэтому
    по имени их легко различить, даже если merged лежит в той же папке.
    """
    if OUTPUT_FILE_RE.search(path.name):
        return True
    return path.name.lower().endswith(f"_{UNKNOWN_FILE_SUFFIX}.csv")


def collect_csv_files(folder: Path, out_dir: Path | None) -> list[Path]:
    """Все CSV из папки (не рекурсивно), кроме наших выходных файлов."""
    files = []
    for p in sorted(folder.iterdir(), key=lambda x: x.name.lower()):
        if not p.is_file() or p.suffix.lower() != ".csv":
            continue
        if is_output_file(p, out_dir):
            continue
        files.append(p)
    return files


def _align_row(row, col_map, width):
    """
    col_map: для каждого канонического столбца — индекс в исходной строке
    или None (столбца не было в этом файле). Лишние хвосты обрезаем.
    """
    aligned = []
    for src_idx in col_map:
        if src_idx is None or src_idx >= len(row):
            aligned.append("")
        else:
            aligned.append(row[src_idx])
    return aligned


def merge_folder(folder, out_dir=None, encoding="cp1251", delimiter="auto",
                 dedup=True, do_sort=True, files=None, log=print):
    """
    Собрать все CSV из папки (или из списка files) в файлы по месяцам в out_dir.
    Возвращает словарь статистики (для печати отчёта и для тестов).
    """
    folder = Path(folder)
    out_dir = Path(out_dir) if out_dir else folder / "merged"
    out_dir.mkdir(parents=True, exist_ok=True)
    if encoding.lower() in ("utf-8", "utf8"):
        out_encoding, out_codec = "utf-8", "utf-8-sig"
    else:
        out_encoding = out_codec = "cp1251"

    source_files = list(files) if files else collect_csv_files(folder, out_dir)
    stats = {
        "files": [],            # по каждому файлу: name/rows/encoding...
        "months": {},           # "2026-07" -> dict(rows, first, last, missing_days)
        "unknown_rows": 0,
        "duplicates_skipped": 0,
        "total_rows": 0,
        "out_dir": str(out_dir),
        "out_encoding": out_encoding,
    }
    if not source_files:
        log(f"CSV не найдены в папке {folder}. "
            f"Положите туда выгрузки Mango (История_вызовов_*.csv).")
        return stats

    canonical_header = None
    canonical_index = {}      # normalize_header -> position
    date_col = 2
    id_col = None
    groups = defaultdict(list)   # (year, month) | None -> [(dt, seq, row)]
    seen_rows = set()
    seq = 0

    for path in source_files:
        header, rows, info = read_csv_file(path)
        if header is None:
            log(f"— {path.name}: пустой файл, пропускаю")
            stats["files"].append(
                {"name": path.name, "rows": 0, "skipped": True, **info})
            continue

        if canonical_header is None:
            canonical_header = header
            canonical_index = {normalize_header(h): i
                               for i, h in enumerate(header)}
            date_col = find_date_column(header)
            id_col = find_id_column(header)
            if delimiter == "auto":
                delimiter = info["delimiter"]
        # Сопоставление столбцов этого файла с каноническими по именам:
        # если набор полей в Mango меняли, значения всё равно лягут правильно.
        src_by_name = {}
        for i, h in enumerate(header):
            src_by_name.setdefault(normalize_header(h), i)
        col_map = [src_by_name.get(normalize_header(h))
                   for h in canonical_header]
        if normalize_header(header[date_col]) != normalize_header(
                canonical_header[date_col]):
            # Дата в этом файле может идти на другой позиции — ищем по имени.
            pass  # col_map уже всё выровнял, date_col относится к canonical

        file_stats = {"name": path.name, "rows": 0, "skipped": False, **info}
        if [normalize_header(h) for h in header] != \
                [normalize_header(h) for h in canonical_header]:
            file_stats["header_differs"] = True
            log(f"! {path.name}: набор полей отличается от первого файла — "
                f"столбцы выровнены по именам заголовков")
        for raw_row in rows:
            row = _align_row(raw_row, col_map, len(canonical_header))
            if dedup:
                # Дубли между пересекающимися выгрузками надёжнее ловить по
                # «Уникальный идентификатор»: один и тот же звонок из разных
                # экспортов может слегка отличаться (например, комментарий
                # правили между выгрузками), а ID у него один. Нет ID —
                # сравниваем строку целиком.
                id_value = (row[id_col].strip()
                            if id_col is not None and id_col < len(row) else "")
                key = ("id", id_value) if id_value else ("row", tuple(row))
                if key in seen_rows:
                    stats["duplicates_skipped"] += 1
                    continue
                seen_rows.add(key)
            dt = parse_dt(row[date_col]) if date_col < len(row) else None
            group_key = (dt.year, dt.month) if dt else None
            groups[group_key].append((dt, seq, row))
            seq += 1
            file_stats["rows"] += 1
            stats["total_rows"] += 1
        stats["files"].append(file_stats)
        log(f"— {path.name}: {file_stats['rows']} строк "
            f"({info['encoding']}, разделитель «{info['delimiter']}»)")

    if canonical_header is None:
        return stats

    # Запись по месяцам
    for group_key in sorted(k for k in groups if k is not None):
        year, month = group_key
        items = groups[group_key]
        if do_sort:
            items.sort(key=lambda it: (it[0] is None, it[0], it[1]))
        rows = [row for _, _, row in items]
        out_name = f"История_вызовов_{year:04d}-{month:02d}.csv"
        _write_csv(out_dir / out_name, canonical_header, rows,
                   out_codec, delimiter)
        dts = [dt for dt, _, _ in items if dt is not None]
        days_present = {dt.date() for dt in dts}
        missing = []
        if days_present:
            cur = min(days_present)
            last = max(days_present)
            while cur <= last:
                if cur not in days_present:
                    missing.append(cur.isoformat())
                cur += timedelta(days=1)
        key = f"{year:04d}-{month:02d}"
        stats["months"][key] = {
            "rows": len(rows),
            "file": out_name,
            "first": min(dts).strftime("%d.%m.%Y %H:%M") if dts else None,
            "last": max(dts).strftime("%d.%m.%Y %H:%M") if dts else None,
            "missing_days": missing,
        }
        log(f"✓ {key}: {len(rows)} строк -> {out_name}")

    if groups.get(None):
        items = groups[None]
        rows = [row for _, _, row in items]
        out_name = f"История_вызовов_{UNKNOWN_FILE_SUFFIX}.csv"
        _write_csv(out_dir / out_name, canonical_header, rows,
                   out_codec, delimiter)
        stats["unknown_rows"] = len(rows)
        log(f"! {len(rows)} строк без понятной даты -> {out_name} "
            f"(проверьте столбец даты в исходных файлах)")

    return stats


def _write_csv(path: Path, header, rows, codec: str, delimiter: str):
    with open(path, "w", encoding=codec, errors="replace", newline="") as fh:
        writer = csv.writer(fh, delimiter=delimiter, lineterminator="\r\n",
                            quoting=csv.QUOTE_MINIMAL)
        writer.writerow(header)
        writer.writerows(rows)


def render_report(stats) -> str:
    """Человекочитаемый итог: по месяцам + дни без звонков (возможны пропуски)."""
    lines = []
    lines.append("=" * 60)
    lines.append(f"Итого строк: {stats['total_rows']}  |  "
                 f"дублей отброшено: {stats['duplicates_skipped']}  |  "
                 f"без даты: {stats['unknown_rows']}")
    for key in sorted(stats["months"]):
        m = stats["months"][key]
        lines.append(f"{key}: {m['rows']} строк, {m['first']} — {m['last']}")
        if m["missing_days"]:
            lines.append(
                f"   ! Дней без звонков внутри периода: "
                f"{', '.join(m['missing_days'])} "
                f"(если в эти дни были звонки — не хватает кусочка выгрузки)")
    lines.append(f"Файлы лежат в: {stats['out_dir']}")
    return "\n".join(lines)


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Склейка CSV-выгрузок Mango Office в файлы по месяцам")
    parser.add_argument(
        "paths", nargs="*",
        help="Папка с CSV (по умолчанию текущая) или список CSV-файлов")
    parser.add_argument(
        "--out", default=None,
        help="Куда писать месячные файлы (по умолчанию: <папка>/merged)")
    parser.add_argument(
        "--encoding", default="cp1251", choices=["cp1251", "utf-8"],
        help="Кодировка выходных файлов (cp1251 — для русского Excel)")
    parser.add_argument(
        "--delimiter", default="auto",
        help="Разделитель выходных файлов (по умолчанию — как в исходниках)")
    parser.add_argument("--no-dedup", action="store_true",
                        help="Не удалять полные дубли строк")
    parser.add_argument("--no-sort", action="store_true",
                        help="Не сортировать по дате звонка")
    parser.add_argument("--watch", action="store_true",
                        help="Непрерывно следить за папкой и пересобирать")
    parser.add_argument("--interval", type=int, default=5,
                        help="Интервал проверки в режиме --watch, сек")
    args = parser.parse_args(argv)

    paths = [Path(p) for p in args.paths]
    files = None
    if len(paths) == 1 and paths[0].is_dir():
        folder = paths[0]
    elif paths and all(p.is_file() for p in paths):
        files = paths
        folder = paths[0].resolve().parent
    elif not paths:
        folder = Path(".")
    else:
        folder = paths[0].parent if paths else Path(".")
        files = [p for p in paths if p.is_file()] or None

    out_dir = Path(args.out) if args.out else None

    def run_once():
        return merge_folder(folder, out_dir=out_dir,
                            encoding=args.encoding,
                            delimiter=args.delimiter,
                            dedup=not args.no_dedup,
                            do_sort=not args.no_sort,
                            files=files)

    if args.watch:
        print(f"Слежу за папкой {folder} (Ctrl+C — стоп)…")
        try:
            while True:
                stats = run_once()
                if stats["total_rows"]:
                    print(render_report(stats))
                time.sleep(args.interval)
        except KeyboardInterrupt:
            print("\nОстановлено.")
        return 0

    stats = run_once()
    if not stats["files"]:
        return 2
    print(render_report(stats))
    return 0


if __name__ == "__main__":
    sys.exit(main())
