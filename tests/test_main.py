import os
import random
import subprocess
import sys
import tempfile
import unittest
from decimal import Decimal
from itertools import product
from pathlib import Path
from time import perf_counter

from openpyxl import Workbook

from main import MONTHS, solve, total

ROOT = Path(__file__).resolve().parents[1]
HEADER = ["Хакатон", *MONTHS]
SAMPLE = ROOT / "Khakatony.xlsx"


class HackathonTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.path = Path(tmp.name) / "входные данные.xlsx"

    def write(self, rows, extra_sheet=False):
        book = Workbook(write_only=True)
        if extra_sheet:
            book.create_sheet("Описание").append(["Правила"])
        sheet = book.create_sheet("События")
        for row in rows:
            sheet.append(row)
        book.save(self.path)
        return self.path

    def cli(self, *args):
        return subprocess.run(
            [sys.executable, ROOT / "main.py", *args], cwd=self.path.parent,
            capture_output=True, encoding="utf-8", env=dict(os.environ, PYTHONIOENCODING="utf-8")
        )

    def test_sample(self):
        best = solve(SAMPLE)
        points = [7000, 75000, 9670, 150000, 40150, 200000, 100000, 16500,
                  75000, 204408, 108200, 120000]
        names = ["Reality Hack @ MIT", "HackIllinois", "LotusHacks", "ETHGlobal Cannes",
                 "ETHPrague", "SuperAI NEXT Hackathon", "ETHGlobal Lisbon",
                 "Africa Deep Tech Challenge", "ETHGlobal Tokyo", "Cal Hacks",
                 "Junction", "Atlassian Codegeist"]
        self.assertEqual([best[m] for m in MONTHS], list(zip(names, points)))
        self.assertEqual(total(best), 1105928)
        result = self.cli()
        self.assertEqual((result.returncode, result.stdout, result.stderr), (0, "1105928\n", ""))
        details = self.cli(SAMPLE, "--details")
        expected = [f"{m} — {n} — {p}" for m, n, p in zip(MONTHS, names, points)]
        self.assertEqual(details.stdout.splitlines(), expected + ["Итого: 1105928"])

    def test_random_against_exhaustive_search(self):
        rng = random.Random(2026)
        for size in (1, 2, 3, 5, 10, 30, 60):
            matrix = [[None] * 12 for _ in range(size)]
            for j in range(12):
                for i in rng.sample(range(size), rng.randint(1, min(size, 2))):
                    matrix[i][j] = rng.randint(-200, 200)
            choices = [[v for v in column if v is not None] for column in zip(*matrix)]
            expected = max(map(sum, product(*choices)))
            order = list(range(13))
            rng.shuffle(order)
            rows = [HEADER] + [[f"Event {i}", *values] for i, values in enumerate(matrix)]
            self.write([[row[k] for k in order] for row in rows])
            self.assertEqual(total(solve(self.path)), expected)

    def test_offset_notes_and_ties(self):
        self.write([[2026], [], [None, " Название хакатона ", *MONTHS],
                    [1, "Первый", -4, 0, *([2] * 10)],
                    [None, None, "Все суммы указаны в долларах"],
                    [2, "Второй", -4, -1, "1 000,25"],
                    [3, "Третий", None, None, 0],
                    [None, "Итого", *([99999] * 12)]], extra_sheet=True)
        best = solve(self.path)
        self.assertEqual(best["Январь"], ("Первый", -4))
        self.assertEqual(best["Февраль"], ("Первый", 0))
        self.assertEqual(total(best), Decimal("1014.25"))
        self.assertEqual(self.cli(self.path.name).stdout, "1014.25\n")

    def test_invalid_tables(self):
        for rows, reason in [
            ([], "не найдена"),
            ([["Только примечание"]], "не найдена"),
            ([MONTHS], "названием"),
            ([HEADER[:-1]], "Декабрь"),
            ([HEADER + ["ЯНВАРЬ"]], "Повторяются"),
            ([HEADER, ["A", *([1] * 10)]], "Ноябрь, Декабрь"),
            ([HEADER, [None, 42]], "нет названия"),
            *[([HEADER, ["A", value, *([1] * 11)]], "некорректные")
              for value in ("NaN", "1 2", True, "нет", "=1+2", "#DIV/0!")]
        ]:
            with self.subTest(rows=rows), self.assertRaisesRegex(ValueError, reason):
                solve(self.write(rows))

    def test_cli_errors(self):
        for filename, content in [("missing.xlsx", None), ("empty.xlsx", b""),
                                  ("broken.xlsx", b"bad"), ("other.csv", b"1")]:
            path = self.path.with_name(filename)
            if content is not None:
                path.write_bytes(content)
            result = self.cli(path)
            self.assertNotEqual(result.returncode, 0)
            self.assertEqual(result.stdout, "")
            self.assertIn("Ошибка", result.stderr)
            self.assertNotIn("Traceback", result.stderr)

    def test_large_file(self):
        def events():
            yield HEADER
            for i in range(30000):
                yield [f"Event {i}", *([None] * (i % 12)), i]

        self.write(events())
        start = perf_counter()
        self.assertEqual(total(solve(self.path)), sum(range(29988, 30000)))
        print(f"30 000 строк за {perf_counter() - start:.2f} с", file=sys.stderr)


if __name__ == "__main__":
    unittest.main()
