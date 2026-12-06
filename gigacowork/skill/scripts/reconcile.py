"""Локальная построчная сверка трёх книг Excel."""

import argparse, calendar, json, re, unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime
from decimal import Decimal as D, InvalidOperation
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

CFG = json.loads(
    (Path(__file__).resolve().parents[1] / "references/config.json").read_text(
        encoding="utf8"
    )
)
LIMIT = D(str(CFG["threshold_percent"]))
if not LIMIT.is_finite() or LIMIT < 0:
    raise ValueError("Недопустимый порог")
HEAD = [
    "ID магазина|Период|Потребление, кВт·ч|Начислено без НДС, руб.|Норматив, кВт·ч|Норматив, руб.|Версия норматива|Отклонение, кВт·ч|Отклонение, % (кВт·ч)|Отклонение, руб.|Отклонение, % (руб.)|Статус|Обоснование",
    "Строка|ID магазина|Период|Документ|Статус|Причина|Действие",
    "Строка|ID магазина|Период|Документ|Правило|Основание|Статус",
]
TITLES = ["Отклонения", "Реестр исключений", "Журнал решений"]
SCHEMAS = {
    "charges": "id периода начало конец документ тип потребление единица сумма",
    "norms": "id периода энергия единица деньги версия дата",
    "stores": "id название",
}
ALIASES = {
    "id": "id магазина",
    "периода": "период (месяц)|период",
    "начало": "начало периода|дата начала периода",
    "конец": "конец периода|дата конца периода",
    "документ": "номер документа|№ документа",
    "тип": "тип начисления",
    "потребление": "потребление|потребление, кВт·ч",
    "единица": "единица измерения",
    "сумма": "сумма без ндс|сумма без ндс, руб.",
    "энергия": "норматив потребления",
    "деньги": "норматив суммы (руб. без ндс)|норматив суммы без ндс|норматив суммы",
    "версия": "версия|версия норматива",
    "дата": "действует с|дата начала действия",
    "название": "название|название магазина",
}


def clean(x: object) -> str:
    return "" if x is None else " ".join(str(x).split())


def norm(x: object) -> str:
    return clean(x).casefold().replace("ё", "е")


def key(x: object) -> str:
    s = re.sub(CFG["id_separators"], "", unicodedata.normalize("NFKC", norm(x)))
    return re.sub(r"\d+", lambda m: m[0].lstrip("0") or "0", s)


def energy(x: object) -> bool:
    return norm(x).replace(" ", "") in CFG["energy_units"]


def number(x: object) -> D | None:
    try:
        v = D(clean(x).replace(" ", "").replace(",", "."))
        if v.is_finite() and abs(v.adjusted()) <= 100:
            return v
    except InvalidOperation:
        pass


def day(x: object, month: bool = False) -> date | None:
    if isinstance(x, datetime):
        x = x.date()
    if not isinstance(x, date):
        for fmt in ["%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"] + (
            ["%Y-%m", "%m.%Y", "%m/%Y", "%Y/%m"] if month else []
        ):
            try:
                x = datetime.strptime(clean(x), fmt).date()
                break
            except ValueError:
                pass
        else:
            return None
    return x.replace(day=1) if month else x


def read(paths: list[Path]) -> dict:
    """Распознать единственную таблицу в каждой книге по заголовкам."""
    labels = {norm(v): k for k, vs in ALIASES.items() for v in vs.split("|")}
    result = {}
    for path in paths:
        book = load_workbook(path, data_only=True)
        found = []
        for ws in book:
            for i, row in enumerate(ws.values, 1):
                names = [labels.get(norm(v)) for v in row]
                for role, cols in SCHEMAS.items():
                    if set(cols.split()) <= set(names):
                        if any(names.count(k) > 1 for k in cols.split()):
                            raise ValueError(f"{path.name}: повтор заголовка")
                        found.append(
                            (role, ws, i, {k: names.index(k) for k in cols.split()})
                        )
        if len(found) != 1:
            raise ValueError(
                f"{path.name}: найдено таблиц {len(found)}, нужна одна. Проверьте листы и обязательные заголовки."
            )
        role, ws, i, idx = found[0]
        if role in result:
            raise ValueError(f"Повторное назначение файла: {role}")
        result[role] = [
            (j, {k: r[n] for k, n in idx.items()})
            for j, r in enumerate(ws.iter_rows(min_row=i + 1, values_only=True), i + 1)
            if any(clean(r[n]) for n in idx.values())
        ]
        book.close()
    if set(result) != set(SCHEMAS):
        raise ValueError("Нужны три разные выгрузки")
    return result


ASK = "Требуется уточнение"
OK = "В норме"
HIGH = "Превышение"
EX = {3: "дубль", 4: "перерасчёт", 5: "неполный месяц"}
ACTION = {
    1: "Запросить исправленную строку выгрузки",
    2: "Сверить ID со справочником магазинов",
    3: "Проверить повтор по первичному документу",
    4: "Сверить с ранее оплаченным периодом",
    5: "Проверить даты и расчёт за часть месяца",
    6: "Запросить действующий норматив у специалиста",
    7: "Уточнить единицы у поставщика",
    8: "Проверить исходные показатели без НДС",
}


def decide(r: dict, stores: Counter, norms: dict, seen: set) -> tuple:
    """Вернуть правило, статус, основание и семь полей расчёта."""

    def stop(i: int, msg: str) -> tuple:
        return i, "Исключение: " + EX[i] if i in EX else ASK, msg, [None] * 7

    k = key(r["id"])
    p = day(r["периода"], True)
    q = number(r["потребление"])
    a = number(r["сумма"])
    missing = [
        label
        for field, label in [
            ("id", "ID магазина"),
            ("периода", "периода"),
            ("потребление", "потребления"),
        ]
        if not clean(r[field])
    ]
    if missing:
        return stop(1, "Нет " + ", ".join(missing))
    if not k or not p or q is None:
        return stop(1, "Некорректный ID, период или потребление")
    if not stores[k]:
        return stop(2, "Магазин не найден")
    if stores[k] > 1:
        return stop(2, "Неоднозначный ID магазина")
    kind = norm(r["тип"])
    doc = clean(r["документ"])
    if not doc or not kind:
        return stop(1, "Нет документа или типа начисления")
    token = k, p, doc, kind
    if token in seen:
        return stop(3, "Дубль")
    seen.add(token)
    if kind == "перерасчет":
        return stop(4, "Перерасчёт")
    if kind != "основное":
        return stop(1, "Неизвестный тип начисления")
    start, end = day(r["начало"]), day(r["конец"])
    last = p.replace(day=calendar.monthrange(p.year, p.month)[1])
    if not start or not end or not p <= start <= end <= last:
        return stop(1, "Некорректные даты периода")
    if (start, end) != (p, last):
        return stop(5, "Неполный месяц")
    candidates = norms[k, p]
    if any(d is None for d, _ in candidates):
        return stop(6, "Неясна дата действия норматива")
    valid = [(d, n) for d, n in candidates if d <= p]
    if not valid:
        return stop(6, "Нет норматива")
    latest = max(d for d, _ in valid)
    chosen = [n for d, n in valid if d == latest]
    if len(chosen) != 1:
        return stop(6, "Конфликт версий")
    n = chosen[0]
    e, m = number(n["энергия"]), number(n["деньги"])
    if not clean(n["версия"]) or e is None or m is None or min(e, m) <= 0:
        return stop(6, "Некорректный норматив")
    if not energy(r["единица"]) or not energy(n["единица"]):
        return stop(
            7,
            (
                "Несовпадение единиц измерения"
                if energy(r["единица"]) != energy(n["единица"])
                and clean(r["единица"])
                and clean(n["единица"])
                else "Уточнить единицу измерения"
            ),
        )
    if a is None:
        return stop(8, "Нет корректной суммы без НДС")
    if min(q, a) < 0:
        return stop(8, "Отрицательное начисление")
    x, y = q - e, a - m
    flags = [
        label
        for delta, base, label in [(x, e, "потребление"), (y, m, "сумма")]
        if delta * 100 > base * LIMIT
    ]
    reason = (
        ("Выше порога: " + " и ".join(flags) if flags else "В пределах порога")
        + f" | Факт / норматив: {q:f} / {e:f} кВт·ч, {a:f} / {m:f} руб. без НДС. Порог {LIMIT}%."
    )
    return (
        8,
        HIGH if flags else OK,
        reason,
        [e, m, n["версия"], x, x * 100 / e, y, y * 100 / m],
    )


def style(ws, widths: list[int]) -> None:
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    for row in ws:
        i = row[0].row
        ws.row_dimensions[i].height = 44 if i == 1 else 54
        for c in row:
            if c.data_type == "f":
                c.data_type = "s"
            bg = (
                "173552"
                if i == 1
                else {HIGH: "FFDFC1", OK: "D7F3E9", ASK: "FFEFBF"}.get(
                    c.value, "F0F6FA" if i % 2 == 0 else "FFFFFF"
                )
            )
            c.fill = PatternFill("solid", fgColor=bg)
            c.font = Font(
                name="Calibri",
                size=11,
                bold=i == 1,
                color="FFFFFF" if i == 1 else "15354A",
            )
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if (
                i > 1
                and ws.title == TITLES[0]
                and c.column in (3, 4, 5, 6, 8, 9, 10, 11)
            ):
                c.number_format = "#,##0.00####" + (
                    '"%"' if c.column in (9, 11) else ""
                )


def run(paths: list[Path], out: Path) -> dict:
    data = read(paths)
    stores = Counter(key(r["id"]) for _, r in data["stores"])
    norms = defaultdict(list)
    for _, n in data["norms"]:
        norms[key(n["id"]), day(n["периода"], True)].append((day(n["дата"]), n))
    wb = Workbook()
    wb.remove(wb.active)
    for title, h in zip(TITLES, HEAD):
        wb.create_sheet(title).append(h.split("|"))
    dev, reg, log = wb.worksheets
    counts = Counter()
    reasons = Counter()
    seen = set()
    for i, r in data["charges"]:
        rule, status, msg, values = decide(r, stores, norms, seen)
        p = day(r["периода"], True)
        ref = [i, r["id"], p.isoformat()[:7] if p else r["периода"], r["документ"]]
        dev.append(
            ref[1:3]
            + [
                number(r["потребление"]) if energy(r["единица"]) else None,
                number(r["сумма"]),
            ]
            + values
            + [status, msg]
        )
        log.append(ref + [rule, msg, status])
        counts[status] += 1
        if status not in (HIGH, OK):
            reg.append(ref + [status, msg, ACTION[rule]])
            reasons[msg] += 1
    for ws, widths in zip(
        wb,
        [
            [18, 15, 19, 21, 18, 18, 15, 18, 18, 18, 18, 30, 65],
            [12, 18, 15, 19, 30, 40, 44],
            [12, 18, 15, 19, 12, 65, 30],
        ],
    ):
        style(ws, widths)
    out.mkdir(parents=True, exist_ok=True)
    target = out / "result.xlsx"
    if target.resolve() in [p.resolve() for p in paths]:
        raise ValueError("Результат совпадает с входным файлом")
    wb.save(target)
    return dict(
        file=str(target),
        total=sum(counts.values()),
        normal=counts[OK],
        excess=counts[HIGH],
        exceptions=sum(v for k, v in counts.items() if k.startswith("Исключение")),
        clarify=counts[ASK],
        reasons=dict(reasons),
        notification=f"Пожалуйста, проверьте строки с превышением ({counts[HIGH]}) и реестр исключений ({sum(reasons.values())}) до согласования. Флаг сам по себе не подтверждает переплату.",
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", nargs=3, type=Path)
    parser.add_argument("--out", type=Path, required=True)
    args = parser.parse_args()
    try:
        print(json.dumps(run(args.files, args.out), ensure_ascii=False))
    except Exception as err:
        parser.error(f"Сверка остановлена. {err}")
