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
    monthly: list[str] = field(default_factory=list)       # месячные выписки (покрывают месяц целиком)
    multiday: list[str] = field(default_factory=list)      # за несколько дней, но не за целый месяц
    monthly_months: set[tuple[int, int]] = field(default_factory=set)  # месяцы, целиком покрытые месячной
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
            covered = full_months(st.period_from, st.period_to)
            if covered:
                # Месячная: по ней — отчёт директора. Отчёты менеджерам за весь месяц не перезаписываем.
                res.monthly.append(name)
                res.new_in_monthly += len(new)
                res.monthly_months |= covered
            else:
                # Дневная или за несколько дней (ручная выгрузка 05.11–30.11) — отчёт менеджерам
                # за каждый день периода, в т.ч. «Поступлений нет».
                if st.is_monthly:
                    res.multiday.append(name)
                d = st.period_from
                while d <= st.period_to:
                    res.days.add((st.org_inn, d))
                    d += timedelta(days=1)
            for op in st.operations:
                res.months.add((op.statement_date.year, op.statement_date.month))
    return res


def full_months(period_from: date, period_to: date) -> set[tuple[int, int]]:
    """Месяцы, целиком попавшие в период выписки (01.10–01.12 → октябрь и ноябрь)."""
    out, y, m = set(), period_from.year, period_from.month
    while (y, m) <= (period_to.year, period_to.month):
        first, last = date(y, m, 1), date(y, m, calendar.monthrange(y, m)[1])
        if period_from <= first and period_to >= last:
            out.add((y, m))
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    return out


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


def rebuild_month(store: Store, rules: Rules, year: int, month: int, out_dir: Path) -> MonthlyResult | None:
    """Отчёт директора за месяц — только из месячной выписки (приходит 1-го числа).
    None — месячной выписки за этот месяц нет ни по одной организации."""
    first = date(year, month, 1)
    last = date(year, month, calendar.monthrange(year, month)[1])
    ops: list = []
    got, missing = [], []
    for o in rules.organizations:
        part = store.monthly_operations(o.inn, first, last)
        if part is None:
            missing.append(o.name)
        else:
            ops += part
            got.append(o.name)
    if not got:
        return None
    tail = "Сводка наверху листа всегда на этом месте — на неё можно ссылаться."
    note = f"По месячной выписке Альфа-Банка за {first:%m.%Y}. {tail}"
    if missing:
        note = f"По месячной выписке Альфа-Банка за {first:%m.%Y}; нет месячной выписки: {', '.join(missing)}. {tail}"
    res = build_monthly(year, month, ops, rules, out_dir, note)
    res.missing_orgs = missing
    return res


def rebuild_managers_day(store: Store, rules: Rules, day: date, out_dir: Path) -> list[tuple[Path, int]]:
    ops = store.operations(day, day)
    return [build_managers(day, o.inn, ops, rules, out_dir) for o in rules.managers_orgs()]
