"""Разбор CSV-выписки Альфа-Банка (Alfa-Бизнес).

Формат: cp1251, табуляция, CRLF. Строка 1 — технические имена колонок,
строка 2 — русские заголовки, дальше по строке на операцию. Шапка выписки
(организация, период) повторяется в каждой строке.

Колонки ищем по имени из строки 1, не по позиции: банк может добавить новые.
"""
from __future__ import annotations

import csv
import hashlib
import io
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

REQUIRED_COLUMNS = (
    "Date", "b_date", "m_date", "Name", "Inn", "Rch",
    "d_c", "date_oper", "number", "sum_rur",
    "plat_name", "plat_inn", "pol_name", "Pol_inn", "TaxKbk", "text70",
)


class StatementFormatError(ValueError):
    """Файл не похож на выписку Альфа-Банка — разбирать нельзя."""


@dataclass(frozen=True)
class Operation:
    org_inn: str
    account: str
    statement_date: date
    d_c: str              # "C" — поступление, "D" — списание
    date_oper: date
    number: str
    amount: Decimal       # всегда положительная, знак — в d_c
    payer_name: str
    payer_inn: str
    payee_name: str
    payee_inn: str
    kbk: str
    purpose: str

    @property
    def key(self) -> str:
        """Ключ операции: одна и та же операция из дневной и месячной выписки совпадает."""
        raw = "|".join([
            self.org_inn, self.account, self.date_oper.isoformat(), self.number, self.d_c,
            str(self.amount), self.payer_inn, self.payee_inn, self.purpose,
        ])
        return hashlib.sha1(raw.encode("utf-8")).hexdigest()


@dataclass
class Statement:
    org_inn: str
    org_name: str
    account: str
    period_from: date
    period_to: date
    operations: list[Operation] = field(default_factory=list)

    @property
    def is_monthly(self) -> bool:
        """Выписка за несколько дней (месячная), а не за один день."""
        return self.period_from != self.period_to


def _date(value: str, column: str) -> date:
    try:
        return datetime.strptime(value.strip(), "%d.%m.%Y").date()
    except ValueError as e:
        raise StatementFormatError(f"колонка {column}: не дата «{value}»") from e


def _amount(value: str) -> Decimal:
    try:
        return Decimal(value.strip().replace(" ", "").replace(",", ".") or "0")
    except InvalidOperation as e:
        raise StatementFormatError(f"колонка sum_rur: не число «{value}»") from e


def _inn(value: str) -> str:
    v = value.strip()
    return "" if v in ("", "0") else v


def _clean(value: str) -> str:
    # Банк экранирует дефис как «'-» (защита от формул в Excel).
    return value.replace("'-", "-").strip()


def parse_text(text: str, source: str = "") -> Statement:
    rows = list(csv.reader(io.StringIO(text, newline=""), delimiter="\t"))
    if len(rows) < 2:
        raise StatementFormatError(f"{source}: нет строк заголовка")
    header = [h.strip() for h in rows[0]]
    missing = [c for c in REQUIRED_COLUMNS if c not in header]
    if missing:
        raise StatementFormatError(f"{source}: нет колонок {', '.join(missing)}")
    idx = {name: header.index(name) for name in REQUIRED_COLUMNS}

    def get(row: list[str], name: str) -> str:
        i = idx[name]
        return row[i] if i < len(row) else ""

    data = [r for r in rows[2:] if any(cell.strip() for cell in r)]
    if not data:
        # Пустая выписка: шапки нет ни в одной строке. Организацию и дату берёт вызывающий
        # (из имени файла / темы письма).
        raise EmptyStatement(source)

    first = data[0]
    st = Statement(
        org_inn=_inn(get(first, "Inn")),
        org_name=_clean(get(first, "Name")),
        account=get(first, "Rch").strip(),
        period_from=_date(get(first, "b_date"), "b_date"),
        period_to=_date(get(first, "m_date"), "m_date"),
    )
    for r in data:
        d_c = get(r, "d_c").strip().upper()
        if d_c not in ("C", "D"):
            raise StatementFormatError(f"{source}: d_c «{d_c}» — ожидается C или D")
        st.operations.append(Operation(
            org_inn=_inn(get(r, "Inn")),
            account=get(r, "Rch").strip(),
            statement_date=_date(get(r, "Date"), "Date"),
            d_c=d_c,
            date_oper=_date(get(r, "date_oper"), "date_oper"),
            number=get(r, "number").strip(),
            amount=_amount(get(r, "sum_rur")),
            payer_name=_clean(get(r, "plat_name")),
            payer_inn=_inn(get(r, "plat_inn")),
            payee_name=_clean(get(r, "pol_name")),
            payee_inn=_inn(get(r, "Pol_inn")),
            kbk=_inn(get(r, "TaxKbk")),
            purpose=_clean(get(r, "text70")),
        ))
    return st


class EmptyStatement(Exception):
    """Выписка без операций — нормальный случай (день без движения)."""


def parse_file(path: Path) -> Statement:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("cp1251")
    except UnicodeDecodeError as e:
        raise StatementFormatError(f"{path.name}: не cp1251") from e
    return parse_text(text, source=path.name)
