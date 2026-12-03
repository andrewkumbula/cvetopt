"""Excel-отчёты по выпискам. Каждый файл целиком собирается из базы."""
from __future__ import annotations

import os
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from cvetopt.statements.parser import Operation
from cvetopt.statements.rules import UNKNOWN, Rules, place

MONTHS = ["", "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
          "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

_thin = Side(style="thin", color="BFBFBF")
_B = Border(top=_thin, bottom=_thin, left=_thin, right=_thin)
_HDR = PatternFill("solid", fgColor="DDE6F0")
_TOT = PatternFill("solid", fgColor="F2F2F2")
_WARN = PatternFill("solid", fgColor="FCE4D6")
_GREY = Font(italic=True, color="666666")
MONEY = "#,##0.00"


class ReportLocked(RuntimeError):
    """Файл отчёта открыт у кого-то в Excel — заменить нельзя."""


def _save(wb: Workbook, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f".~{path.stem}.tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, path)
    except PermissionError as e:
        tmp.unlink(missing_ok=True)
        raise ReportLocked(f"файл занят (открыт в Excel?): {path}") from e


def _header(ws, row: int, cols: list[str]) -> None:
    for j, c in enumerate(cols, 1):
        x = ws.cell(row, j, c)
        x.font = Font(bold=True); x.fill = _HDR; x.border = _B
        x.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")


def _widths(ws, widths: list[int]) -> None:
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def _put(ws, i: int, vals: list, fmt: dict[int, str]) -> None:
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v)
        c.border = _B
        c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left" if j == 1 else None)
        if j in fmt:
            c.number_format = fmt[j]


def short_name(name: str) -> str:
    import re
    n = re.sub(r"(?i)^ОБЩЕСТВО С ОГРАНИЧЕННОЙ ОТВЕТСТВЕННОСТЬЮ", "ООО", name.strip())
    n = re.sub(r"(?i)^ИНДИВИДУАЛЬНЫЙ ПРЕДПРИНИМАТЕЛЬ", "ИП", n)
    return re.sub(r"\s*Р/С\s*\d+.*$", "", n)


# ---------------------------------------------------------------- менеджерам

def managers_file_name(org_short: str, day: date) -> str:
    return f"Поступления {org_short} {day:%d.%m.%Y}.xlsx"


def build_managers(day: date, org_inn: str, ops: list[Operation], rules: Rules, out_dir: Path) -> tuple[Path, int]:
    """Поступления от контрагентов за день. Пустой день — файл «Поступлений нет»."""
    org = rules.org_name(org_inn) or org_inn
    rows = [o for o in ops if o.org_inn == org_inn and o.statement_date == day and rules.is_for_managers(o)]
    wb = Workbook(); ws = wb.active; ws.title = "Поступления"
    ws["A1"] = f"{org} — поступления от контрагентов за {day:%d.%m.%Y}"
    ws["A1"].font = Font(bold=True, size=13)
    _header(ws, 3, ["Дата выписки", "Сумма, ₽", "Плательщик", "ИНН плательщика", "Назначение платежа"])
    _widths(ws, [13, 14, 42, 16, 80])
    if not rows:
        ws["A4"] = "Поступлений нет"; ws["A4"].font = Font(italic=True, size=12)
    for i, o in enumerate(rows, 4):
        _put(ws, i, [o.statement_date, o.amount, short_name(o.payer_name), o.payer_inn, o.purpose],
             {1: "DD.MM.YYYY", 2: MONEY, 4: "@"})
    if rows:
        t = len(rows) + 4
        ws.cell(t, 1, "Итого").font = Font(bold=True)
        c = ws.cell(t, 2, f"=SUM(B4:B{t - 1})"); c.font = Font(bold=True); c.number_format = MONEY
    ws.freeze_panes = "A4"
    short = org.replace("ООО «", "").replace("»", "").strip()
    path = Path(out_dir) / managers_file_name(short, day)
    _save(wb, path)
    return path, len(rows)


# ---------------------------------------------------------------- месячный
#
# Один лист. Сверху — сводки по таблицам из rules.monthly_tables (на постоянных
# местах, на них можно ссылаться), под ними — списки платежей к каждой таблице,
# в конце — «Не разобрано», если есть. Формулы сводок ссылаются на свой список.

LIST_COLS = ["Дата выписки", "Организация", "Статья", "Вид", "Получатель", "ИНН получателя",
             "КБК", "Назначение платежа", "Сумма, ₽"]
LIST_W = [26, 16, 16, 24, 34, 15, 22, 70, 14]


@dataclass
class MonthlyResult:
    path: Path
    totals: dict[tuple[str, str], Decimal] = field(default_factory=dict)  # (организация, статья) → сумма
    unknown: list[Operation] = field(default_factory=list)
    missing_orgs: list[str] = field(default_factory=list)   # организации без месячной выписки


def monthly_file_name(year: int, month: int) -> str:
    return f"{MONTHS[month]} {year}.xlsx"


def build_monthly(year: int, month: int, ops: list[Operation], rules: Rules, out_dir: Path,
                  note: str) -> MonthlyResult:
    orgs = [o.name for o in rules.organizations]
    order = {o.inn: k for k, o in enumerate(rules.organizations)}
    month_ops = [o for o in ops if (o.statement_date.year, o.statement_date.month) == (year, month)
                 and o.org_inn in order]
    placed: dict[str, list[tuple[Operation, str, str]]] = defaultdict(list)
    res = MonthlyResult(path=Path(out_dir) / monthly_file_name(year, month))
    for o in sorted(month_ops, key=lambda x: (x.statement_date, order[x.org_inn])):
        p = place(o, rules)
        if p is None:
            continue
        placed[p.table].append((o, p.article, p.kind))
        if p.table == UNKNOWN:
            res.unknown.append(o)
        else:
            key = (rules.org_name(o.org_inn), p.article)
            res.totals[key] = res.totals.get(key, Decimal(0)) + o.amount

    names = {o.inn: o.name for o in rules.organizations}
    wb = Workbook(); ws = wb.active; ws.title = f"{MONTHS[month]} {year}"
    ws["A1"] = f"{MONTHS[month]} {year} — налоги и расходы"; ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = note; ws["A2"].font = _GREY
    _widths(ws, LIST_W)
    total_col = len(orgs) + 2
    last_org_col = get_column_letter(len(orgs) + 1)

    # 1. Сводки: раскладка строк, формулы заполним, когда узнаем, где списки.
    r = 4
    summaries = []   # (таблица, crit-колонка, [(строка, метка)])
    for t in rules.monthly_tables:
        labels = list(t.rows)
        for _, art, kind in placed.get(t.name, []):
            lab = art if t.summary_by == "article" else kind
            if lab not in labels:
                labels.append(lab)
        ws.cell(r, 1, t.title).font = Font(bold=True, size=12)
        _header(ws, r + 1, ["", *orgs, "Всего"])
        rows = []
        for k, lab in enumerate(labels):
            i = r + 2 + k
            ws.cell(i, 1, lab).border = _B; ws.cell(i, 1).font = Font(bold=True)
            rows.append((i, lab))
        end = r + 2 + len(labels) - 1
        if len(labels) > 1:
            end += 1
            ws.cell(end, 1, "Итого").font = Font(bold=True)
            for j in range(1, total_col + 1):
                c = ws.cell(end, j); c.fill = _TOT; c.border = _B
                if j > 1:
                    L = get_column_letter(j)
                    c.value = f"=SUM({L}{r + 2}:{L}{end - 1})"; c.number_format = MONEY; c.font = Font(bold=True)
        summaries.append((t, "C" if t.summary_by == "article" else "D", rows))
        r = end + 2

    # 2. Списки платежей к каждой таблице.
    r += 1
    ranges: dict[str, tuple[int, int]] = {}
    for t in rules.monthly_tables:
        ranges[t.name] = _list(ws, r, f"Платежи — {t.title}", placed.get(t.name, []), names)
        r = ranges[t.name][1] + 3
    if placed.get(UNKNOWN):
        a, b = _list(ws, r, f"{UNKNOWN} — списания без правила, в итоги не вошли", placed[UNKNOWN], names, warn=True)
        ws.cell(a - 2, 1).font = Font(bold=True, size=12, color="C65911")
        ws.sheet_properties.tabColor = "ED7D31"

    # 3. Формулы сводок — по своему списку.
    for t, crit, rows in summaries:
        a, b = ranges[t.name]
        for i, lab in rows:
            for j, org in enumerate(orgs, 2):
                f = f'=SUMIFS(I{a}:I{b},B{a}:B{b},"{org}",{crit}{a}:{crit}{b},"{lab}")'
                c = ws.cell(i, j, f); c.number_format = MONEY; c.border = _B
            c = ws.cell(i, total_col, f"=SUM(B{i}:{last_org_col}{i})"); c.number_format = MONEY; c.border = _B

    if not any(o.kbk for items in placed.values() for o, _, _ in items):
        ws.column_dimensions["G"].hidden = True
    _save(wb, res.path)
    return res


def _list(ws, r: int, title: str, items: list[tuple[Operation, str, str]], names: dict[str, str],
          warn: bool = False) -> tuple[int, int]:
    """Список платежей с заголовком в строке r. → (первая, последняя строка данных)."""
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    _header(ws, r + 1, LIST_COLS)
    first = r + 2
    if not items:
        ws.cell(first, 1, "Платежей нет").font = _GREY
        return first, first
    for k, (o, art, kind) in enumerate(items):
        i = first + k
        _put(ws, i, [o.statement_date, names.get(o.org_inn, o.org_inn), art, kind, short_name(o.payee_name),
                     o.payee_inn, o.kbk, o.purpose, o.amount],
             {1: "DD.MM.YYYY", 6: "@", 7: "@", 9: MONEY})
        if warn:
            for j in range(1, 10):
                ws.cell(i, j).fill = _WARN
    last = first + len(items) - 1
    ws.cell(last + 1, 8, "Итого").font = Font(bold=True)
    c = ws.cell(last + 1, 9, f"=SUM(I{first}:I{last})"); c.font = Font(bold=True); c.number_format = MONEY
    return first, last

