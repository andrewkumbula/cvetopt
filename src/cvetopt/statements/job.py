"""Прогон «Выписки» для веб-интерфейса и расписания."""
from __future__ import annotations

import asyncio
import calendar
import hashlib
import os
import re
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from cvetopt.core.job_manager import job_log, job_step
from cvetopt.core.settings import EnvSettings, StatementsConfig
from cvetopt.statements.mail import fetch_statement_attachments
from cvetopt.statements.pipeline import (
    ingest, missing_days, rebuild_managers_day, rebuild_month,
)
from cvetopt.statements.reports import ReportLocked
from cvetopt.statements.rules import Rules, load_rules
from cvetopt.statements.store import Store


_WIN_DRIVE = re.compile(r"^[A-Za-z]:[\\/]")


def _abs(env: EnvSettings, raw: str) -> Path:
    # Путь вида D:\… вне Windows (проверка на маке) — в data/statements/out/<последняя папка>.
    if _WIN_DRIVE.match(raw) and os.name != "nt":
        return env.project_root / "data" / "statements" / "out" / re.split(r"[\\/]", raw.rstrip("\\/"))[-1]
    p = Path(raw)
    return p if p.is_absolute() else env.project_root / p


@dataclass
class Paths:
    rules: Path
    db: Path
    inbox: Path
    managers: Path
    owner: Path


def paths(env: EnvSettings, cfg: StatementsConfig | None = None) -> Paths:
    cfg = cfg or env.yaml_config().statements
    return Paths(_abs(env, cfg.rules_path), _abs(env, cfg.db_path), _abs(env, cfg.inbox_dir),
                 _abs(env, cfg.managers_dir), _abs(env, cfg.owner_dir))


def load_statement_rules(p: Paths) -> Rules:
    if not p.rules.exists():
        raise RuntimeError(
            f"Выписки: нет файла правил {p.rules}. Скопируйте туда statements_rules.example.yaml "
            "и впишите ИНН организаций и контрагентов."
        )
    return load_rules(p.rules)


@dataclass
class RunSummary:
    new_operations: int = 0
    managers_files: list[str] = field(default_factory=list)
    month_files: list[str] = field(default_factory=list)
    unknown: int = 0
    yesterday_covered: bool = False   # для расписания: выписки за вчера есть у всех организаций


def _month_range(y: int, m: int) -> tuple[date, date]:
    return date(y, m, 1), date(y, m, calendar.monthrange(y, m)[1])


async def run_statements_job(job_id: str, env: EnvSettings, *, fetch_mail: bool = True,
                             files: list[Path] | None = None, month: tuple[int, int] | None = None,
                             summary: RunSummary | None = None) -> None:
    """Почта (и/или файлы) → база → отчёты менеджерам за новые дни → месячные файлы.

    month — только пересобрать этот месяц из базы, без почты.
    """
    cfg = env.yaml_config().statements
    p = paths(env, cfg)
    rules = load_statement_rules(p)
    res = summary if summary is not None else RunSummary()
    loop = asyncio.get_running_loop()

    def thread_log(msg: str) -> None:
        asyncio.run_coroutine_threadsafe(job_log(job_id, msg), loop).result(timeout=60)

    explicit: list[Path] = list(files or [])
    if fetch_mail and month is None:
        await job_step(job_id, "Выписки: проверяю почту")
        got = await asyncio.to_thread(fetch_statement_attachments, env, cfg, p.inbox, thread_log)
        if not got:
            await job_log(job_id, "Выписки: новых писем от банка нет")

    with Store(p.db) as store:
        days: set[date] = set()
        months: set[tuple[int, int]] = set()
        # Всё, что лежит в архиве писем и ещё не разобрано (в т.ч. после сбоя прошлого прогона),
        # плюс файлы, выбранные вручную.
        to_ingest: list[tuple[Path, str]] = []
        candidates = explicit + (sorted(x for x in p.inbox.glob("*") if x.suffix.lower() in (".zip", ".csv"))
                                 if month is None and p.inbox.exists() else [])
        for f in candidates:
            sha = hashlib.sha1(f.read_bytes()).hexdigest()
            if f in explicit or not store.is_processed(sha):
                to_ingest.append((f, sha))
        if to_ingest:
            await job_step(job_id, f"Выписки: разбираю файлов — {len(to_ingest)}")
            r = await asyncio.to_thread(ingest, [f for f, _ in to_ingest], store, rules)
            for f, sha in to_ingest:
                store.mark_processed(sha, f.name)
            res.new_operations = r.new_operations
            await job_log(job_id, f"Выписки: операций {r.operations}, новых {r.new_operations}")
            if r.empty:
                await job_log(job_id, f"Выписки: пустые (день без движения): {', '.join(r.empty)}")
            if r.monthly:
                tail = (f"; операций, которых не было в дневных выписках: {r.new_in_monthly}"
                        if r.new_in_monthly else "; всё совпало с дневными выписками")
                await job_log(job_id, f"Выписки: месячная выписка {', '.join(r.monthly)}{tail}")
            if r.multiday:
                await job_log(job_id, f"Выписки: за несколько дней (не за целый месяц — отчёт директора "
                                      f"по ней не собирается, менеджерам — за каждый день): {', '.join(r.multiday)}")
            for warn in r.unknown_org:
                await job_log(job_id, f"Выписки: неизвестная организация — {warn}")
            days = {d for inn, d in r.days if any(o.inn == inn and o.managers_report for o in rules.organizations)}
            # Отчёт директора — только из месячной выписки: пересобираем месяцы, которые она покрыла.
            months = set(r.monthly_months)
        if month:
            months = {month}

        for d in sorted(days):
            try:
                for path, n in await asyncio.to_thread(rebuild_managers_day, store, rules, d, p.managers):
                    res.managers_files.append(str(path))
                    await job_log(job_id, f"Выписки: менеджерам — {path.name}, поступлений {n}")
            except ReportLocked as e:
                await job_log(job_id, f"Выписки: {e} — закройте файл и запустите ещё раз")
                raise

        for y, m in sorted(months):
            try:
                mr = await asyncio.to_thread(rebuild_month, store, rules, y, m, p.owner)
            except ReportLocked as e:
                await job_log(job_id, f"Выписки: {e} — закройте файл и запустите ещё раз")
                raise
            if mr is None:
                await job_log(job_id, f"Выписки: за {m:02d}.{y} месячной выписки нет — отчёт директора "
                                      "собирается только из неё (приходит 1-го числа)")
                continue
            res.month_files.append(str(mr.path))
            res.unknown += len(mr.unknown)
            if mr.missing_orgs:
                await job_log(job_id, f"Выписки: в {mr.path.name} нет месячной выписки по: {', '.join(mr.missing_orgs)}")
            totals = ", ".join(f"{org} {art} {v:,.2f}".replace(",", " ") for (org, art), v in sorted(mr.totals.items()))
            await job_log(job_id, f"Выписки: {mr.path.name} — {totals or 'платежей нет'}")
            for o in mr.unknown:
                await job_log(job_id, f"Выписки: НЕ РАЗОБРАНО {o.statement_date:%d.%m} {o.amount} — "
                                      f"{o.payee_name} | {o.purpose[:80]}")

        yesterday = date.today() - timedelta(days=1)
        first = yesterday.replace(day=1)
        gaps = missing_days(store, rules, first, yesterday)
        for org, ds in gaps.items():
            shown = ", ".join(f"{d:%d.%m}" for d in ds[-10:])
            await job_log(job_id, f"Выписки: нет выписки {org} за {shown}" + (" …" if len(ds) > 10 else ""))
        res.yesterday_covered = not any(yesterday in ds for ds in gaps.values())
        for org in missing_monthly(store, rules, date.today()):
            await job_log(job_id, f"Выписки: нет месячной выписки {org} за прошлый месяц — отчёт директора не собран")

    if res.unknown:
        await job_step(job_id, f"Выписки: не разобрано списаний — {res.unknown}. "
                               "Они в конце месячного файла; добавьте правило в data/statements/rules.yaml")
    await job_step(job_id, "Выписки: готово")


def missing_monthly(store: Store, rules: Rules, today: date) -> list[str]:
    """Со 2-го числа: организации без месячной выписки за прошлый месяц."""
    if today.day < 2:
        return []
    prev_last = today.replace(day=1) - timedelta(days=1)
    a, b = _month_range(prev_last.year, prev_last.month)
    return [o.name for o in rules.organizations if store.monthly_statement(o.inn, a, b) is None]


def statements_status(env: EnvSettings) -> dict:
    """Для вкладки «Запуск»: последняя выписка, пропуски, «Не разобрано» за текущий месяц."""
    cfg = env.yaml_config().statements
    p = paths(env, cfg)
    out: dict = {"enabled": cfg.enabled, "rules": p.rules.exists(), "managers_dir": str(p.managers),
                 "owner_dir": str(p.owner), "orgs": [], "unknown": [], "error": ""}
    if not p.rules.exists():
        out["error"] = f"Нет файла правил {p.rules}"
        return out
    try:
        rules = load_rules(p.rules)
    except Exception as e:  # noqa: BLE001 — показать в интерфейсе, а не упасть
        out["error"] = f"Файл правил не читается: {e}"
        return out
    if not p.db.exists():
        out["orgs"] = [{"name": o.name, "last": "", "missing": []} for o in rules.organizations]
        return out
    yesterday = date.today() - timedelta(days=1)
    first = yesterday.replace(day=1)
    with Store(p.db) as store:
        gaps = missing_days(store, rules, first, yesterday)
        for o in rules.organizations:
            last = store.last_statement_day(o.inn)
            prev_last = date.today().replace(day=1) - timedelta(days=1)
            pa, pb = _month_range(prev_last.year, prev_last.month)
            ms = store.monthly_statement(o.inn, pa, pb)
            out["orgs"].append({"name": o.name, "last": last.isoformat() if last else "",
                                "missing": [d.isoformat() for d in gaps.get(o.name, [])],
                                "monthly_month": f"{prev_last:%m.%Y}",
                                "monthly": ms[1][:10] if ms else ""})
        from cvetopt.statements.rules import UNKNOWN, place
        a, b = _month_range(yesterday.year, yesterday.month)
        for op in store.operations(a, b):
            pl = place(op, rules)
            if pl and pl.table == UNKNOWN and rules.org_name(op.org_inn):
                out["unknown"].append({"date": op.statement_date.isoformat(), "org": rules.org_name(op.org_inn),
                                       "amount": str(op.amount), "payee": op.payee_name,
                                       "payee_inn": op.payee_inn, "purpose": op.purpose})
    return out
