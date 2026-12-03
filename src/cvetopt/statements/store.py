"""База операций (SQLite). Каждая операция хранится один раз — по ключу."""
from __future__ import annotations

import sqlite3
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from cvetopt.statements.parser import Operation, Statement

_SCHEMA = """
CREATE TABLE IF NOT EXISTS operations (
    key TEXT PRIMARY KEY,
    org_inn TEXT NOT NULL,
    account TEXT NOT NULL,
    statement_date TEXT NOT NULL,
    d_c TEXT NOT NULL,
    date_oper TEXT NOT NULL,
    number TEXT NOT NULL,
    amount_kop INTEGER NOT NULL,
    payer_name TEXT, payer_inn TEXT,
    payee_name TEXT, payee_inn TEXT,
    kbk TEXT, purpose TEXT,
    source TEXT, loaded_at TEXT
);
CREATE INDEX IF NOT EXISTS ix_ops_date ON operations(statement_date);
CREATE TABLE IF NOT EXISTS files (
    sha1 TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    processed_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS statement_ops (
    statement_id INTEGER NOT NULL,
    key TEXT NOT NULL,
    PRIMARY KEY (statement_id, key)
);
CREATE TABLE IF NOT EXISTS statements (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    org_inn TEXT NOT NULL,
    account TEXT NOT NULL,
    period_from TEXT NOT NULL,
    period_to TEXT NOT NULL,
    source TEXT,
    ops_total INTEGER NOT NULL,
    ops_new INTEGER NOT NULL,
    loaded_at TEXT NOT NULL
);
"""


class Store:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.path.parent.mkdir(parents=True, exist_ok=True)
        # Прогон вызывает базу из рабочих потоков (asyncio.to_thread) — по очереди, не одновременно.
        self.db = sqlite3.connect(self.path, check_same_thread=False)
        self.db.executescript(_SCHEMA)

    def close(self) -> None:
        self.db.close()

    def __enter__(self) -> "Store":
        return self

    def __exit__(self, *exc) -> None:
        self.close()

    def add(self, st: Statement, source: str = "") -> tuple[int, list[Operation]]:
        """Добавить выписку. → (всего операций, новые операции)."""
        now = datetime.now().isoformat(timespec="seconds")
        new: list[Operation] = []
        with self.db:
            for op in st.operations:
                cur = self.db.execute(
                    "INSERT OR IGNORE INTO operations VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (op.key, op.org_inn, op.account, op.statement_date.isoformat(), op.d_c,
                     op.date_oper.isoformat(), op.number, int(op.amount * 100),
                     op.payer_name, op.payer_inn, op.payee_name, op.payee_inn,
                     op.kbk, op.purpose, source, now),
                )
                if cur.rowcount:
                    new.append(op)
            cur = self.db.execute(
                "INSERT INTO statements (org_inn, account, period_from, period_to, source, ops_total, ops_new, loaded_at)"
                " VALUES (?,?,?,?,?,?,?,?)",
                (st.org_inn, st.account, st.period_from.isoformat(), st.period_to.isoformat(),
                 source, len(st.operations), len(new), now),
            )
            # Какие операции были в этой выписке — чтобы собрать отчёт именно из месячной.
            self.db.executemany("INSERT OR IGNORE INTO statement_ops VALUES (?, ?)",
                                [(cur.lastrowid, op.key) for op in st.operations])
        return len(st.operations), new

    def add_empty(self, org_inn: str, account: str, day: date, source: str = "") -> None:
        """Пустая выписка за день — запоминаем, что она была (для проверки пропусков)."""
        with self.db:
            self.db.execute(
                "INSERT INTO statements (org_inn, account, period_from, period_to, source, ops_total, ops_new, loaded_at)"
                " VALUES (?,?,?,?,?,0,0,?)",
                (org_inn, account, day.isoformat(), day.isoformat(), source,
                 datetime.now().isoformat(timespec="seconds")),
            )

    _OP_COLS = ("SELECT o.org_inn, o.account, o.statement_date, o.d_c, o.date_oper, o.number, o.amount_kop,"
                " o.payer_name, o.payer_inn, o.payee_name, o.payee_inn, o.kbk, o.purpose FROM operations o")

    def operations(self, date_from: date, date_to: date) -> list[Operation]:
        """Операции по дате выписки в диапазоне (включительно), из всех выписок."""
        rows = self.db.execute(
            self._OP_COLS + " WHERE o.statement_date BETWEEN ? AND ? ORDER BY o.statement_date, o.rowid",
            (date_from.isoformat(), date_to.isoformat()),
        ).fetchall()
        return self._ops(rows)

    def monthly_statement(self, org_inn: str, first: date, last: date) -> tuple[str, str] | None:
        """Последняя загруженная выписка организации, покрывающая весь месяц: (файл, когда загружена)."""
        row = self.db.execute(
            "SELECT id, source, loaded_at FROM statements WHERE org_inn = ? AND period_from <= ? AND period_to >= ?"
            " ORDER BY id DESC LIMIT 1",
            (org_inn, first.isoformat(), last.isoformat()),
        ).fetchone()
        return (row[1] or "", row[2]) if row else None

    def monthly_operations(self, org_inn: str, first: date, last: date) -> list[Operation] | None:
        """Операции месяца из месячной выписки организации; None — месячной выписки нет."""
        row = self.db.execute(
            "SELECT id FROM statements WHERE org_inn = ? AND period_from <= ? AND period_to >= ?"
            " ORDER BY id DESC LIMIT 1",
            (org_inn, first.isoformat(), last.isoformat()),
        ).fetchone()
        if not row:
            return None
        rows = self.db.execute(
            self._OP_COLS + " JOIN statement_ops s ON s.key = o.key WHERE s.statement_id = ?"
            " AND o.statement_date BETWEEN ? AND ? ORDER BY o.statement_date, o.rowid",
            (row[0], first.isoformat(), last.isoformat()),
        ).fetchall()
        return self._ops(rows)

    @staticmethod
    def _ops(rows) -> list[Operation]:
        return [
            Operation(
                org_inn=r[0], account=r[1], statement_date=date.fromisoformat(r[2]), d_c=r[3],
                date_oper=date.fromisoformat(r[4]), number=r[5], amount=Decimal(r[6]) / 100,
                payer_name=r[7] or "", payer_inn=r[8] or "", payee_name=r[9] or "",
                payee_inn=r[10] or "", kbk=r[11] or "", purpose=r[12] or "",
            )
            for r in rows
        ]

    def covered_days(self, org_inn: str, date_from: date, date_to: date) -> set[date]:
        """Дни, за которые у организации есть выписка (дневная, пустая или месячная)."""
        rows = self.db.execute(
            "SELECT period_from, period_to FROM statements WHERE org_inn = ?"
            " AND period_to >= ? AND period_from <= ?",
            (org_inn, date_from.isoformat(), date_to.isoformat()),
        ).fetchall()
        days: set[date] = set()
        for a, b in rows:
            d, end = date.fromisoformat(a), date.fromisoformat(b)
            while d <= end:
                if date_from <= d <= date_to:
                    days.add(d)
                d = date.fromordinal(d.toordinal() + 1)
        return days

    def is_processed(self, sha1: str) -> bool:
        return self.db.execute("SELECT 1 FROM files WHERE sha1 = ?", (sha1,)).fetchone() is not None

    def mark_processed(self, sha1: str, name: str) -> None:
        with self.db:
            self.db.execute("INSERT OR IGNORE INTO files VALUES (?,?,?)",
                            (sha1, name, datetime.now().isoformat(timespec="seconds")))

    def last_statement_day(self, org_inn: str) -> date | None:
        row = self.db.execute(
            "SELECT MAX(period_to) FROM statements WHERE org_inn = ?", (org_inn,)
        ).fetchone()
        return date.fromisoformat(row[0]) if row and row[0] else None
