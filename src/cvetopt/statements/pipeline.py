"""Загрузка выписок в базу и пересборка отчётов."""
from __future__ import annotations

import calendar
import io
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from cvetopt.statements.parser import EmptyStatement, StatementFormatError, parse_text
from cvetopt.statements.reports import MonthlyResult, build_managers, build_monthly
from cvetopt.statements.rules import Rules
from cvetopt.statements.store import Store

# Выписка_<20 цифр счёта>_01.12.2026.csv — счёт и дата в имени файла
_NAME_RX = re.compile(r"(\d{20})_(\d{2}\.\d{2}\.\d{4})")


@dataclass
class IngestResult:
    files: int = 0
    operations: int = 0
    new_operations: int = 0
    empty: list[str] = field(default_factory=list)
    monthly: list[str] = field(default_factory=list)       # месячные выписки (сверка)
    days: set[tuple[str, date]] = field(default_factory=set)   # (ИНН, дата выписки) — для отчёта менеджерам
    months: set[tuple[int, int]] = field(default_factory=set)
    new_in_monthly: int = 0   # операции, которых не было в дневных выписках
    unknown_org: list[str] = field(default_factory=list)


def _csv_payloads(path: Path) -> list[tuple[str, bytes]]:
    """CSV из файла или из ZIP-архива банка."""
    if path.suffix.lower() == ".zip":
        out = []
        with zipfile.ZipFile(path) as z:
            for info in z.infolist():
                name = Path(info.filename).name
                if name.lower().endswith(".csv") and info.file_size < 50_000_000:
                    out.append((name, z.read(info)))
        return out
    return [(path.name, path.read_bytes())]


def ingest(paths: list[Path], store: Store, rules: Rules,
           account_inn: dict[str, str] | None = None) -> IngestResult:
    """Разобрать файлы (CSV или ZIP) и положить операции в базу."""
    res = IngestResult()
    known = {o.inn for o in rules.organizations}
    if account_inn is None:
        account_inn = rules.account_inn()
    for path in paths:
        for name, raw in _csv_payloads(Path(path)):
            res.files += 1
            try:
                text = raw.decode("cp1251")
            except UnicodeDecodeError as e:
                raise StatementFormatError(f"{name}: не cp1251") from e
            try:
                st = parse_text(text, source=name)
            except EmptyStatement:
                m = _NAME_RX.search(name)
                if m and account_inn and m.group(1) in account_inn:
                    d = date(*reversed([int(x) for x in m.group(2).split(".")]))
                    store.add_empty(account_inn[m.group(1)], m.group(1), d, source=name)
                    res.days.add((account_inn[m.group(1)], d))
                    res.months.add((d.year, d.month))
                res.empty.append(name)
                continue
            if st.org_inn not in known:
                res.unknown_org.append(f"{name}: {st.org_name} (ИНН {st.org_inn})")
                continue
            total, new = store.add(st, source=name)
            res.operations += total
            res.new_operations += len(new)
            if st.is_monthly:
                res.monthly.append(name)
                res.new_in_monthly += len(new)
            else:
                res.days.add((st.org_inn, st.period_from))
            for op in st.operations:
                res.months.add((op.statement_date.year, op.statement_date.month))
    return res


def month_note(store: Store, rules: Rules, year: int, month: int, monthly_loaded: bool) -> str:
    first = date(year, month, 1)
    last = date(year, month, calendar.monthrange(year, month)[1])
    lasts = [d for o in rules.organizations if (d := store.last_statement_day(o.inn))]
    upto = min(min(lasts), last) if lasts else first
    tail = "Сводка наверху листа всегда на этом месте — на неё можно ссылаться."
    if monthly_loaded:
        return f"Сверено с месячной выпиской Альфа-Банка. {tail}"
    return f"По выпискам Альфа-Банка по {upto:%d.%m.%Y} включительно. {tail}"


def missing_days(store: Store, rules: Rules, date_from: date, date_to: date) -> dict[str, list[date]]:
    """Дни без выписки по каждой организации (выписка приходит и в выходные)."""
    out: dict[str, list[date]] = {}
    for o in rules.organizations:
        have = store.covered_days(o.inn, date_from, date_to)
        gaps, d = [], date_from
        while d <= date_to:
            if d not in have:
                gaps.append(d)
            d += timedelta(days=1)
        if gaps:
            out[o.name] = gaps
    return out


def rebuild_month(store: Store, rules: Rules, year: int, month: int, out_dir: Path,
                  monthly_loaded: bool = False) -> MonthlyResult:
    first = date(year, month, 1)
    last = date(year, month, calendar.monthrange(year, month)[1])
    ops = store.operations(first, last)
    return build_monthly(year, month, ops, rules, out_dir,
                         month_note(store, rules, year, month, monthly_loaded))


def rebuild_managers_day(store: Store, rules: Rules, day: date, out_dir: Path) -> list[tuple[Path, int]]:
    ops = store.operations(day, day)
    return [build_managers(day, o.inn, ops, rules, out_dir) for o in rules.managers_orgs()]
