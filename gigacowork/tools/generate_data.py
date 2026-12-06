"""Фиксированные сценарии. Эталон задан вручную, без импорта навыка."""

from pathlib import Path
from datetime import date
import argparse, calendar
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def save(path: Path, title: str, header: str, rows: list) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(header.split("|"))
    for row in rows:
        ws.append(row)
    for col in ws.columns:
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(
            15, min(44, max(len(str(c.value)) for c in col) + 4)
        )
        for c in col:
            c.font = Font(
                name="Calibri",
                color="FFFFFF" if c.row == 1 else "18374A",
                bold=c.row == 1,
            )
            c.fill = PatternFill(
                "solid",
                fgColor=(
                    "125963" if c.row == 1 else "EFF6F7" if c.row % 2 == 0 else "FFFFFF"
                ),
            )
            c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 36
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    wb.save(path)


def generate(folder: Path, ru: bool) -> None:
    folder.mkdir(exist_ok=True, parents=True)
    names = (
        ["Начисления", "Нормативы", "Справочник магазинов", "Эталон"]
        if ru
        else ["charges", "norms", "stores", "expected"]
    )
    c, n, s, g = [folder / (x + ".xlsx") for x in names]
    stores = []
    norms = []
    charges = []
    gold = []
    unit = "кВт·ч"
    for i, name in enumerate(
        "Айва Ветер Галька Дюна Ель Жасмин Залив Ива Клён Лён".split(), 1
    ):
        stores.append(
            [
                f"TT-{i:03}",
                f"Лавка «{name}»",
                f"A{i}",
                f"M{i}",
                80 + 7 * i,
                "08–22",
                "работает",
            ]
        )
        for month, base in [(1, 1000), (2, 800), (3, 500)]:
            if (i, month) == (8, 1):
                continue
            norms.append(
                [
                    f"tt{i}",
                    f"2024-{month:02}",
                    0 if (i, month) == (9, 1) else base,
                    unit,
                    5 * base,
                    "v1",
                    date(2023, 12, 1),
                    "Зимний профиль" if month < 3 else "Весенний профиль",
                ]
            )
    for i, m, d, v, b in [
        (1, 1, 1, "v2", 1200),
        (1, 1, 2, "v3", 2000),
        (10, 1, 1, "v2", 900),
        (10, 1, 1, "v3", 950),
    ]:
        norms.append(
            [
                f"TT{i}",
                f"2024-{m:02}",
                b,
                unit,
                b * 5,
                v,
                date(2024, m, d),
                "Уточнение профиля",
            ]
        )
    ok = "В норме"
    hi = "Превышение"
    ask = "Требуется уточнение"
    fine = "В пределах порога"

    def case(
        label,
        i,
        m,
        q,
        a,
        rule,
        reason,
        status=ask,
        expected=None,
        *,
        doc=None,
        kind="Основное",
        start=1,
        u=unit,
        ident=None,
        period=True,
    ):
        j = len(charges) + 1
        row = [
            ident if ident is not None else f"TT-{i:03}",
            f"A{i}",
            f"M{i}",
            f"2024-{m:02}" if period else None,
            date(2024, m, start),
            date(2024, m, calendar.monthrange(2024, m)[1]),
            doc or f"D{j:03}",
            kind,
            q,
            u,
            round(a / q, 6) if q and a is not None else None,
            a,
            a / 5 if a is not None else None,
            a * 1.2 if a is not None else None,
        ]
        charges.append(row)
        gold.append(
            [
                j + 1,
                *row[0:4:3],
                q if u == unit else None,
                a,
                *(expected or [None] * 7),
                status,
                reason,
                rule,
                expected is None,
                f"C{j:02} · {label}",
                row[6],
            ]
        )

    case(
        "Точное совпадение",
        2,
        1,
        1000,
        5000,
        8,
        fine,
        ok,
        [1000, 5000, "v1", 0, 0, 0, 0],
    )
    case(
        "Оба ровно 10%",
        3,
        1,
        1100,
        5500,
        8,
        fine,
        ok,
        [1000, 5000, "v1", 100, 10, 500, 10],
    )
    case(
        "Только энергия",
        4,
        1,
        1101,
        5000,
        8,
        "Выше порога: потребление",
        hi,
        [1000, 5000, "v1", 101, 10.1, 0, 0],
    )
    case(
        "Только сумма",
        5,
        1,
        990,
        5501,
        8,
        "Выше порога: сумма",
        hi,
        [1000, 5000, "v1", -10, -1, 501, 10.02],
    )
    case(
        "Оба показателя",
        6,
        1,
        1200,
        6000,
        8,
        "Выше порога: потребление и сумма",
        hi,
        [1000, 5000, "v1", 200, 20, 1000, 20],
    )
    case(
        "Разные ID и будущая v3",
        1,
        1,
        1080,
        5400,
        8,
        fine,
        ok,
        [1200, 6000, "v2", -120, -10, -600, -10],
        ident=" tt / 0001 ",
    )
    case("Повтор C01", 2, 1, 1000, 5000, 3, "Дубль", "Исключение: дубль", doc="D001")
    case(
        "Часть месяца",
        7,
        1,
        700,
        3500,
        5,
        "Неполный месяц",
        "Исключение: неполный месяц",
        start=4,
    )
    case(
        "Корректировка за часть месяца",
        7,
        1,
        -10,
        -50,
        4,
        "Перерасчёт",
        "Исключение: перерасчёт",
        kind="Перерасчёт",
        start=4,
    )
    case("Нет записи", 8, 1, 600, 3000, 6, "Нет норматива")
    case("Мощность", 3, 1, 45, 300, 7, "Несовпадение единиц измерения", u="кВт")
    case("Пропуск ID", 2, 1, 100, 500, 1, "Нет ID магазина", ident="")
    case("Пропуск месяца", 2, 1, 100, 500, 1, "Нет периода", period=False)
    case("Пропуск объёма", 2, 1, None, 500, 1, "Нет потребления")
    case("Чужой ID", 99, 1, 100, 500, 2, "Магазин не найден")
    case("Нулевая база", 9, 1, 100, 500, 6, "Некорректный норматив")
    case("Равные даты", 10, 1, 100, 500, 6, "Конфликт версий")
    case("29 февраля", 1, 2, 840, 4200, 8, fine, ok, [800, 4000, "v1", 40, 5, 200, 5])
    case("Нет суммы", 3, 2, 800, None, 8, "Нет корректной суммы без НДС")
    case("Минус в основном", 4, 2, -2, -10, 8, "Отрицательное начисление")
    case(
        "Дубль до перерасчёта",
        7,
        1,
        -10,
        -50,
        3,
        "Дубль",
        "Исключение: дубль",
        kind="Перерасчёт",
        start=4,
        doc="D009",
    )
    case(
        "Смена сезона",
        2,
        3,
        400,
        2000,
        8,
        fine,
        ok,
        [500, 2500, "v1", -100, -20, -500, -20],
    )
    case(
        "Нулевой факт",
        3,
        3,
        0,
        0,
        8,
        fine,
        ok,
        [500, 2500, "v1", -500, -100, -2500, -100],
    )
    case(
        "Выше на копейку от границы",
        4,
        3,
        550,
        2750.01,
        8,
        "Выше порога: сумма",
        hi,
        [500, 2500, "v1", 50, 10, 250.01, 10.0004],
    )
    save(
        c,
        "Начисления",
        "ID магазина|Лицевой счёт|Счётчик|Период (месяц)|Начало периода|Конец периода|Номер документа|Тип начисления|Потребление|Единица измерения|Тариф|Сумма без НДС|НДС|Сумма с НДС",
        charges,
    )
    save(
        n,
        "Нормативы",
        "ID магазина|Период (месяц)|Норматив потребления|Единица измерения|Норматив суммы (руб. без НДС)|Версия|Действует с|Описание расчёта",
        norms,
    )
    save(
        s,
        "Магазины",
        "ID магазина|Название|Лицевой счёт|Счётчик|Площадь (м²)|Режим работы|Состояние",
        stores,
    )
    save(
        g,
        "Контроль",
        "Строка|ID магазина|Период|Потребление, кВт·ч|Начислено без НДС, руб.|Норматив, кВт·ч|Норматив, руб.|Версия норматива|Отклонение, кВт·ч|Отклонение, % (кВт·ч)|Отклонение, руб.|Отклонение, % (руб.)|Статус|Причина|Правило|В реестре|Сценарий|Документ",
        gold,
    )


if __name__ == "__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--out", type=Path, default=Path("."))
    p.add_argument("--english", action="store_true")
    args = p.parse_args()
    generate(args.out, not args.english)
