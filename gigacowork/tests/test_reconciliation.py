"""Независимые сценарии и изменения структуры входных книг."""

import unittest, tempfile
from pathlib import Path
from openpyxl import load_workbook
from skill.scripts import reconcile as app
from tools.evaluate import DATA, FILES, ROOT, score, tables


class Cases(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.out = Path(cls.tmp.name)
        cls.paths = [ROOT / p for p in FILES]
        app.run(cls.paths, cls.out)
        cls.result = cls.out / "result.xlsx"
        cls.base = tables(cls.result)

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_reference(self):
        self.assertEqual(score(self.result)["correct"], 24)

    def test_layout(self):
        paths = []
        for i, p in enumerate(self.paths):
            w = load_workbook(p)
            s = w.active
            rows = list(s.values)
            w.remove(s)
            s = w.create_sheet("Лист X")
            s.append(["Отчёт"])
            for r in rows:
                s.append(["extra", *reversed(r)])
            path = self.out / f"x{i}.xlsx"
            w.save(path)
            paths.append(path)
        app.run(paths[::-1], self.out / "layout")
        got = tables(self.out / "layout/result.xlsx")
        for name, rows in self.base.items():
            self.assertEqual(got[name][0], rows[0])
            self.assertEqual(
                got[name][1:],
                (
                    rows[1:]
                    if name == "Отклонения"
                    else [(r[0] + 1, *r[1:]) for r in rows[1:]]
                ),
            )

    def change(self, i, fn):
        w = load_workbook(self.paths[i])
        fn(w, w.active)
        p = self.out / "changed.xlsx"
        w.save(p)
        paths = self.paths.copy()
        paths[i] = p
        app.run(paths, self.out / "new")
        return tables(self.out / "new/result.xlsx")["Журнал решений"][1]

    def test_ambiguous(self):
        with self.assertRaises(ValueError):
            self.change(0, lambda w, s: w.copy_worksheet(s))

    def test_duplicate_role(self):
        with self.assertRaises(ValueError):
            app.read([self.paths[0]] * 3)

    def test_collision(self):
        self.assertEqual(
            self.change(2, lambda w, s: s.append(["tt2", "Вторая точка"]))[5],
            "Неоднозначный ID магазина",
        )

    def test_future_only(self):
        self.assertEqual(
            self.change(1, lambda w, s: s.__setitem__("G5", "2024-01-02"))[5],
            "Нет норматива",
        )

    def test_bad_date(self):
        self.assertEqual(
            self.change(0, lambda w, s: s.__setitem__("F2", "31.02.2024"))[6], app.ASK
        )

    def test_threshold(self):
        from unittest.mock import patch

        with patch.object(app, "LIMIT", app.D("9")):
            app.run(self.paths, self.out / "limit")
            self.assertEqual(
                tables(self.out / "limit/result.xlsx")["Отклонения"][2][11], app.HIGH
            )


def scenario(j):
    def test(self):
        gold = tables(DATA / "expected.xlsx")["Контроль"][j]
        d = self.base["Отклонения"][j]
        l = self.base["Журнал решений"][j]
        self.assertEqual(
            (d[11], l[4], d[12].split(" | ")[0]),
            (gold[12], gold[14], gold[13]),
            gold[16],
        )

    return test


for j in range(1, 25):
    setattr(Cases, f"test_C{j:02}", scenario(j))
