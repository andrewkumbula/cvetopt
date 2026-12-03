"""Ручной запуск без интерфейса.

    uv run python -m cvetopt.statements ingest <файлы .csv/.zip ...>
    uv run python -m cvetopt.statements managers 2026-12-01
    uv run python -m cvetopt.statements month 2026-11

Пути: --db (база), --rules (правила), --managers-dir, --owner-dir.
"""
from __future__ import annotations

import argparse
import calendar
from datetime import date
from pathlib import Path

from cvetopt.statements.pipeline import ingest, missing_days, rebuild_managers_day, rebuild_month
from cvetopt.statements.rules import load_rules
from cvetopt.statements.store import Store

_ROOT = Path(__file__).resolve().parents[3]


def main() -> None:
    ap = argparse.ArgumentParser(prog="cvetopt.statements")
    ap.add_argument("--db", type=Path, default=_ROOT / "data" / "statements" / "operations.sqlite")
    ap.add_argument("--rules", type=Path, default=_ROOT / "data" / "statements" / "rules.yaml")
    ap.add_argument("--managers-dir", type=Path, default=_ROOT / "data" / "statements" / "out" / "Менеджеры")
    ap.add_argument("--owner-dir", type=Path, default=_ROOT / "data" / "statements" / "out" / "Владелец")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("ingest"); p.add_argument("files", nargs="+", type=Path)
    p = sub.add_parser("managers"); p.add_argument("day", type=date.fromisoformat)
    p = sub.add_parser("month"); p.add_argument("month", help="ГГГГ-ММ")
    a = ap.parse_args()

    rules = load_rules(a.rules)
    with Store(a.db) as store:
        if a.cmd == "ingest":
            r = ingest(a.files, store, rules)
            print(f"файлов {r.files}, операций {r.operations}, новых {r.new_operations}")
            if r.empty: print("пустые:", ", ".join(r.empty))
            if r.monthly: print(f"месячные: {', '.join(r.monthly)} (новых из них {r.new_in_monthly})")
            if r.multiday: print("за несколько дней (не месячные):", ", ".join(r.multiday))
            if r.unknown_org: print("неизвестные организации:", "; ".join(r.unknown_org))
        elif a.cmd == "managers":
            for path, n in rebuild_managers_day(store, rules, a.day, a.managers_dir):
                print(f"{path} — поступлений {n}")
        elif a.cmd == "month":
            y, m = (int(x) for x in a.month.split("-"))
            res = rebuild_month(store, rules, y, m, a.owner_dir)
            if res is None:
                print(f"за {a.month} месячной выписки нет — отчёт директора не собран")
                return
            print(res.path)
            if res.missing_orgs:
                print("  нет месячной выписки:", ", ".join(res.missing_orgs))
            for (org, art), v in sorted(res.totals.items()):
                print(f"  {org:12} {art:14} {v:>14,.2f}")
            if res.unknown:
                print(f"  не разобрано: {len(res.unknown)}")
                for o in res.unknown:
                    print(f"    {o.statement_date} {o.amount:>12} {o.payee_name[:40]} | {o.purpose[:60]}")
            first = date(y, m, 1)
            month_end = date(y, m, calendar.monthrange(y, m)[1])
            lasts = [d for o in rules.organizations if (d := store.last_statement_day(o.inn))]
            upto = min(max(lasts), month_end) if lasts else first
            for org, days in missing_days(store, rules, first, upto).items():
                print(f"  нет выписок {org}: {len(days)} дн. ({days[0]:%d.%m}…{days[-1]:%d.%m})")


if __name__ == "__main__":
    main()
