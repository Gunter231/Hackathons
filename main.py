"""Максимальная сумма очков за 12 независимых месяцев."""

import argparse
import re
import sys
import zlib
from decimal import Decimal, localcontext
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

MONTHS = "Январь Февраль Март Апрель Май Июнь Июль Август Сентябрь Октябрь Ноябрь Декабрь".split()
ALIASES = {key: month for month in MONTHS for key in (month.lower(), month[:3].lower())}
ALIASES.update({"сент": "Сентябрь", "нояб": "Ноябрь"})
NAMES = {"хакатон", "хакатоны", "название", "мероприятие", "название хакатона",
         "название мероприятия", "наименование", "наименование хакатона",
         "наименование мероприятия", "hackathon", "event", "name"}
SERVICE = re.compile(r"^(?:итого|всего|итог|сумма|максимум|среднее|примечани[ея]|комментарий)(?:$|[\s:])", re.I)
NUMBER = re.compile(r"[+-]?(?:(?:\d{1,3}(?:[ \u00a0\u202f]\d{3})+|\d+)(?:[.,]\d*)?|[.,]\d+)(?:[eE][+-]?\d+)?")


def sheet_rows(sheet):
    sheet.reset_dimensions()
    for number, cells in enumerate(sheet.iter_rows(values_only=True), 1):
        row = {}
        for index, value in enumerate(cells, 1):
            if value is not None and (text := str(value).strip()):
                row[get_column_letter(index)] = text
        if row:
            yield number, row


def header(row):
    names, columns = [], {}
    duplicates = []
    for col, value in row.items():
        key = " ".join(value.casefold().split()).rstrip(".")
        if key in NAMES:
            names.append(col)
        if month := ALIASES.get(key):
            if month in columns:
                duplicates.append(month)
            columns[month] = col
    if not columns or (not names and len(columns) < 2):
        return None
    if len(names) != 1:
        raise ValueError("Требуется один столбец с названием хакатона")
    if duplicates:
        raise ValueError("Повторяются месяцы: " + ", ".join(duplicates))
    missing = [m for m in MONTHS if m not in columns]
    if missing:
        raise ValueError("Отсутствуют месяцы: " + ", ".join(missing))
    return names[0], columns


def optimize(rows, name_col, columns):
    best = {}
    for number, row in rows:
        name = row.get(name_col)
        if name and SERVICE.match(name):
            continue
        for month, col in columns.items():
            raw = row.get(col)
            if raw is None:
                continue
            if not name:
                if NUMBER.fullmatch(raw):
                    raise ValueError(f"{col}{number}: нет названия хакатона")
                continue  # Текстовое примечание вне столбца названий.
            if not NUMBER.fullmatch(raw):
                raise ValueError(f"{col}{number}: некорректные данные для «{name}» ({raw})")
            score = Decimal("".join(raw.split()).replace(",", "."))
            if month not in best or score > best[month][1]:
                best[month] = (name, score)
    missing = [m for m in MONTHS if m not in best]
    if missing:
        raise ValueError("Нет доступных мероприятий: " + ", ".join(missing))
    return best


def solve(path):
    path = Path(path)
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Поддерживаются только файлы .xlsx")
    if not path.stat().st_size:
        raise ValueError("Файл пуст")
    problem = None
    book = load_workbook(path, read_only=True, keep_links=False)
    try:
        for sheet in book.worksheets:
            title = sheet.title
            rows = sheet_rows(sheet)
            for number, row in rows:
                try:
                    layout = header(row)
                except ValueError as exc:
                    problem = f"{title}, строка {number}: {exc}"
                    continue
                if layout:
                    try:
                        return optimize(rows, *layout)
                    except ValueError as exc:
                        raise ValueError(f"{title}: {exc}") from exc
    finally:
        book.close()
    raise ValueError(problem or "Таблица хакатонов не найдена")


def total(best):
    scores = [score for _, score in best.values()]
    # Два дополнительных разряда достаточны для суммы 12 чисел.
    with localcontext() as ctx:
        ctx.prec = max(s.adjusted() for s in scores) - min(s.as_tuple().exponent for s in scores) + 3
        return sum(scores)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", nargs="?", type=Path, default=Path(__file__).with_name("Khakatony.xlsx"))
    parser.add_argument("--details", action="store_true", help="показать выбор по месяцам")
    args = parser.parse_args()
    try:
        best = solve(args.file)
        result = total(best)
    except FileNotFoundError:
        message = f"Файл не найден: {args.file}"
    except (ValueError, OSError, ArithmeticError) as exc:
        message = str(exc)
    except (BadZipFile, ParseError, InvalidFileException, EOFError, RuntimeError,
            zlib.error, LookupError, TypeError, AttributeError) as exc:
        message = f"Повреждённый или некорректный XLSX: {exc}"
    else:
        if args.details:
            for month in MONTHS:
                name, score = best[month]
                print(f"{month} — {name} — {score:f}")
            print(f"Итого: {result:f}")
        else:
            print(f"{result:f}")
        return 0
    print(f"Ошибка: {message}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    sys.exit(main())
