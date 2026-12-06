"""Сравнение значений ячеек. Допуск 1e-8, причина до разделителя |, остальное строго."""

from pathlib import Path
import subprocess, sys, json, time, hashlib
from datetime import datetime, timezone
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "test_data"
FILES = ["test_data/" + x + ".xlsx" for x in ("charges", "norms", "stores")]


def tables(path: Path) -> dict:
    return {ws.title: list(ws.values) for ws in load_workbook(path, data_only=True)}


def equal(a, b) -> bool:
    if type(a) in (int, float) and type(b) in (int, float):
        return abs(a - b) <= 1e-8
    return type(a) == type(b) and a == b


def score(path: Path, expected: Path = DATA / "expected.xlsx") -> dict:
    gold = tables(expected)["Контроль"]
    fields = gold[0][:16]
    rows = gold[1:]
    book = tables(path)
    assert list(book) == ["Отклонения", "Реестр исключений", "Журнал решений"]
    dev, reg, log = book.values()
    assert dev[0] == gold[0][1:13] + ("Обоснование",)
    assert reg[0] == (
        "Строка",
        "ID магазина",
        "Период",
        "Документ",
        "Статус",
        "Причина",
        "Действие",
    )
    assert log[0] == (
        "Строка",
        "ID магазина",
        "Период",
        "Документ",
        "Правило",
        "Основание",
        "Статус",
    )
    assert len(dev) == len(log) == len(gold)
    assert [r[0] for r in log[1:]] == [r[0] for r in rows]
    assert [r[0] for r in reg[1:]] == [r[0] for r in rows if r[15]]
    index = {r[0]: r for r in reg[1:]}
    hits = [0] * len(fields)
    full = bad = flags = 0
    errors = []
    for e, d, l in zip(rows, dev[1:], log[1:]):
        actual = (l[0], *d[:12], d[12].split(" | ")[0], l[4], l[0] in index)
        matches = [equal(x, y) for x, y in zip(actual, e)]
        matches[12] &= l[5] == d[12] and l[6] == d[11] and l[1:4] == (e[1], e[2], e[17])
        if l[0] in index:
            r = index[l[0]]
            matches[15] &= r[:4] == l[:4] and r[4:6] == d[11:13] and bool(r[6])
        if d[11] == "Превышение":
            valid = all(
                t in d[12]
                for t in [
                    f"{e[3]} / {e[5]} кВт·ч",
                    f"{e[4]} / {e[6]} руб.",
                    "Порог 10%",
                ]
            )
            flags += valid
            matches[12] &= valid
        hits = [x + y for x, y in zip(hits, matches)]
        full += all(matches)
        bad += sum(x is not None and y is None for x, y in zip(actual, e))
        if not all(matches):
            errors.append([e[16], [k for k, v in zip(fields, matches) if not v]])
    return dict(
        rows=len(rows),
        correct=full,
        accuracy=100 * full / len(rows),
        fields_pct={k: 100 * v / len(rows) for k, v in zip(fields, hits)},
        invented=bad,
        explained_flags=flags,
        structure=True,
        errors=errors,
    )


def main() -> None:
    results = ROOT / "results"
    runs = []
    baseline = None
    for i in range(1, 4):
        out = Path("results") / f"run_{i}"
        (ROOT / out).mkdir(exist_ok=True, parents=True)
        cmd = [sys.executable, "skill/scripts/reconcile.py", *FILES, "--out", str(out)]
        ts = datetime.now(timezone.utc).isoformat()
        start = time.perf_counter()
        proc = subprocess.run(
            cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf8", check=True
        )
        duration = round(time.perf_counter() - start, 5)
        path = ROOT / out / "result.xlsx"
        content = tables(path)
        if baseline is None:
            baseline = content
        record = dict(
            utc=ts,
            seconds=duration,
            tool="Python " + sys.version.split()[0],
            model=None,
            command=["python"] + cmd[1:],
            inputs={
                p: hashlib.sha256((ROOT / p).read_bytes()).hexdigest() for p in FILES
            },
            stdout=json.loads(proc.stdout),
            stderr=proc.stderr,
            identical=content == baseline,
            **score(path),
        )
        runs.append(record)
        (ROOT / out / "log.json").write_text(
            json.dumps(record, ensure_ascii=False, indent=2), encoding="utf8"
        )
        print(i, duration, record["accuracy"], record["errors"])
    (results / "metrics.json").write_text(
        json.dumps(runs, ensure_ascii=False, indent=2), encoding="utf8"
    )
    if not all(
        r["accuracy"] == 100 and r["identical"] and not r["invented"] for r in runs
    ):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
