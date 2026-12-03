"""Выписки Альфа-Банка: разбор, правила, база, отчёты.

Обычные тесты — на выдуманных строках и statements_rules.example.yaml
(ИНН выдуманные: репозиторий публичный). Контрольный прогон — на настоящих
правилах data/statements/rules.yaml и выписках test/statements/ (в git не
попадают); без них он пропускается.
"""
import json
import re
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from cvetopt.statements.parser import EmptyStatement, StatementFormatError, parse_text
from cvetopt.statements.pipeline import ingest, missing_days, rebuild_managers_day, rebuild_month
from cvetopt.statements.rules import UNKNOWN, load_rules, place
from cvetopt.statements.store import Store

ROOT = Path(__file__).resolve().parents[1]
RULES = load_rules(ROOT / "statements_rules.example.yaml")
REAL = ROOT / "test" / "statements"
REAL_RULES = ROOT / "data" / "statements" / "rules.yaml"

ORG1, ORG2, ALFA, BUH = "1111111111", "222222222222", "7728168971", "3333333333"
ORG1_NAME = "ООО «Пример»"
COLS = ["statement_unid", "Date", "b_date", "m_date", "Name", "Inn", "Rch", "d_c", "oper", "date_oper",
        "number", "sum_rur", "plat_name", "plat_inn", "pol_name", "Pol_inn", "TaxKbk", "text70"]


def row(d_c, amount, *, payer=("Кто-то", "111"), payee=("Кому-то", "222"), kbk="0", text="",
        day="30.11.2026", org=(ORG1, "ООО \"ПРИМЕР\"", "40702810000000000001"), period=None, number="1"):
    p_from, p_to = period or (day, day)
    return {"statement_unid": "", "Date": day, "b_date": p_from, "m_date": p_to, "Name": org[1],
            "Inn": org[0], "Rch": org[2], "d_c": d_c, "oper": "01", "date_oper": day, "number": number,
            "sum_rur": amount, "plat_name": payer[0], "plat_inn": payer[1], "pol_name": payee[0],
            "Pol_inn": payee[1], "TaxKbk": kbk, "text70": text}


def csv_text(rows, cols=COLS):
    lines = ["\t".join(cols), "\t".join("рус" for _ in cols)]
    lines += ["\t".join(r.get(c, "") for c in cols) for r in rows]
    return "\r\n".join(lines) + "\r\n"


def write_csv(dir_, name, rows, cols=COLS):
    p = Path(dir_) / name
    p.write_bytes(csv_text(rows, cols).encode("cp1251"))
    return p


class ParserTests(unittest.TestCase):
    def test_columns_by_name_not_position(self):
        cols = list(reversed(COLS)) + ["НоваяКолонка"]
        st = parse_text(csv_text([row("C", "1 234,50", text="Оплата '-цветы")], cols))
        op = st.operations[0]
        self.assertEqual(op.amount, Decimal("1234.50"))
        self.assertEqual(op.purpose, "Оплата -цветы")
        self.assertEqual(op.org_inn, ORG1)
        self.assertFalse(st.is_monthly)

    def test_missing_column_stops(self):
        cols = [c for c in COLS if c != "d_c"]
        with self.assertRaises(StatementFormatError) as e:
            parse_text(csv_text([row("C", "1,00")], cols))
        self.assertIn("d_c", str(e.exception))

    def test_empty_statement(self):
        with self.assertRaises(EmptyStatement):
            parse_text(csv_text([]))

    def test_monthly_by_period(self):
        st = parse_text(csv_text([row("D", "1,00", period=("01.11.2026", "30.11.2026"))]))
        self.assertTrue(st.is_monthly)


class RulesTests(unittest.TestCase):
    def kind(self, **kw):
        op = parse_text(csv_text([row("D", "100,00", **kw)])).operations[0]
        p = place(op, RULES)
        return None if p is None else (p.table, p.article, p.kind)

    def test_tax_by_kbk(self):
        self.assertEqual(self.kind(kbk="18201061201010000510", payee=("Казначейство", "7727406020")),
                         ("Налоги и бухгалтерия", "Налоги", "ЕНП"))

    def test_buh_only_by_inn(self):
        self.assertEqual(self.kind(payee=("Бухгалтерская фирма", BUH))[1], "Бухгалтерия")

    def test_alfa(self):
        a = ("АО \"Альфа-Банк\"", ALFA)
        self.assertEqual(self.kind(payee=a, text="Комиссия за обсл.счета за период")[2], "Обслуживание счёта")
        self.assertEqual(self.kind(payee=a, text="Ком'-я за внеш.перевод")[2], "Перевод на счёт физлица")
        self.assertEqual(self.kind(payee=a, text="C3 Возвр. по согл. в СБП")[0], "Возвраты СБП")
        self.assertIsNone(self.kind(payee=a, text="C3 Комиссия к возм. по дог."))
        self.assertIsNone(self.kind(payee=a, text="АВАНС ПО ЗАРАБОТНОЙ ПЛАТЕ"))

    def test_known_ignored_and_unknown(self):
        self.assertIsNone(self.kind(payee=("Арендодатель", "4444444444")))
        self.assertEqual(self.kind(payee=("Новый поставщик", "999"))[0], UNKNOWN)
        self.assertEqual(self.kind(payee=("АО \"Альфа-Банк\"", ALFA), text="Новая комиссия")[0], UNKNOWN)

    def test_credit_not_in_monthly(self):
        op = parse_text(csv_text([row("C", "1,00")])).operations[0]
        self.assertIsNone(place(op, RULES))


class PipelineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.dir = Path(self.tmp.name)
        self.store = Store(self.dir / "ops.sqlite")

    def tearDown(self):
        self.store.close()
        self.tmp.cleanup()

    def test_repeat_and_monthly_do_not_double(self):
        rows = [row("D", "3490,00", payee=("АО \"Альфа-Банк\"", ALFA), text="Комиссия за обсл.счета", number="5")]
        day = write_csv(self.dir, "d.csv", rows)
        r1 = ingest([day], self.store, RULES)
        r2 = ingest([day], self.store, RULES)
        monthly_rows = [dict(x, b_date="01.11.2026", m_date="30.11.2026") for x in rows]
        monthly_rows.append(row("D", "1393,00", kbk="18201061201010000510", number="6",
                                period=("01.11.2026", "30.11.2026"), day="06.11.2026"))
        r3 = ingest([write_csv(self.dir, "m.csv", monthly_rows)], self.store, RULES)
        self.assertEqual((r1.new_operations, r2.new_operations), (1, 0))
        self.assertEqual((r3.new_operations, r3.new_in_monthly), (1, 1))
        self.assertEqual(len(self.store.operations(date(2026, 11, 1), date(2026, 11, 30))), 2)

    def test_managers_report(self):
        rows = [row("C", "12522,00", payer=("ИП Покупатель", "999999999999"), text="Оплата за цветы"),
                row("C", "2850,00", payer=("АО \"АЛЬФА-БАНК\"", ALFA), text="Возм. по согл. в СБП"),
                row("D", "100,00")]
        ingest([write_csv(self.dir, "d.csv", rows)], self.store, RULES)
        (path, n), = rebuild_managers_day(self.store, RULES, date(2026, 11, 30), self.dir / "m")
        self.assertEqual(n, 1)
        ws = load_workbook(path).active
        self.assertEqual(ws["C4"].value, "ИП Покупатель")
        self.assertEqual(ws["D4"].value, "999999999999")
        (path, n), = rebuild_managers_day(self.store, RULES, date(2026, 11, 29), self.dir / "m")
        self.assertEqual(load_workbook(path).active["A4"].value, "Поступлений нет")

    def test_monthly_one_sheet_formulas_point_to_lists(self):
        a = ("АО \"Альфа-Банк\"", ALFA)
        rows = [row("D", "1393,00", kbk="18201061201010000510", number="1"),
                row("D", "42122,50", payee=("Бухгалтерская фирма", BUH), number="2"),
                row("D", "3490,00", payee=a, text="Комиссия за обсл.счета", number="3"),
                row("D", "2450,00", payee=a, text="Возвр. по согл. в СБП", number="4"),
                row("D", "500,00", payee=("Новый", "999"), number="5")]
        nov = ("01.11.2026", "30.11.2026")
        ingest([write_csv(self.dir, "m.csv", [dict(r, b_date=nov[0], m_date=nov[1]) for r in rows])],
               self.store, RULES)
        res = rebuild_month(self.store, RULES, 2026, 11, self.dir / "o")
        self.assertEqual(res.missing_orgs, ["ИП Пример"])
        self.assertIn("нет месячной выписки: ИП Пример", load_workbook(res.path).active["A2"].value)
        self.assertEqual(res.totals[(ORG1_NAME, "Налоги")], Decimal("1393.00"))
        self.assertEqual(res.totals[(ORG1_NAME, "Банк")], Decimal("3490.00"))
        self.assertEqual(len(res.unknown), 1)
        wb = load_workbook(res.path)
        self.assertEqual(wb.sheetnames, ["Ноябрь 2026"])
        ws = wb.active
        cells = {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value}
        # Сводка «Налоги» ссылается на строки списка, где лежит налог.
        f = ws.cell(cells["Налоги"], 2).value
        first = int(re.search(r"\(I(\d+):", f).group(1))
        self.assertEqual(float(ws.cell(first, 9).value), 1393.0)
        self.assertIn(f"{UNKNOWN} — списания без правила, в итоги не вошли", cells)

    def test_owner_report_only_from_monthly_statement(self):
        """Дневные выписки отчёт директора не создают; из месячной берутся только её операции."""
        tax = row("D", "1393,00", kbk="18201061201010000510", number="1", day="06.11.2026")
        ingest([write_csv(self.dir, "d.csv", [tax])], self.store, RULES)
        self.assertIsNone(rebuild_month(self.store, RULES, 2026, 11, self.dir / "o"))
        extra = row("D", "100,00", kbk="18201061201010000510", number="2", day="07.11.2026")
        r = ingest([write_csv(self.dir, "d2.csv", [extra])], self.store, RULES)   # только дневная
        self.assertEqual(r.monthly_months, set())
        m = ingest([write_csv(self.dir, "m.csv", [dict(tax, b_date="01.11.2026", m_date="30.11.2026")])],
                   self.store, RULES)
        self.assertEqual(m.monthly_months, {(2026, 11)})
        res = rebuild_month(self.store, RULES, 2026, 11, self.dir / "o")
        self.assertEqual(res.totals[(ORG1_NAME, "Налоги")], Decimal("1393.00"))   # без дневной на 100

    def test_partial_period_gives_managers_days_not_owner_report(self):
        """Выгрузка 28.11–30.11: менеджерам — каждый день периода, директору — ничего."""
        per = ("28.11.2026", "30.11.2026")
        rows = [row("C", "500,00", payer=("ИП Покупатель", "999999999999"), day="29.11.2026", period=per)]
        r = ingest([write_csv(self.dir, "p.csv", rows)], self.store, RULES)
        self.assertEqual(r.monthly, [])
        self.assertEqual(r.multiday, ["p.csv"])
        self.assertEqual({d for _, d in r.days}, {date(2026, 11, 28), date(2026, 11, 29), date(2026, 11, 30)})
        self.assertIsNone(rebuild_month(self.store, RULES, 2026, 11, self.dir / "o"))
        self.assertEqual(missing_days(self.store, RULES, date(2026, 11, 28), date(2026, 11, 30)).get(ORG1_NAME), None)

    def test_monthly_does_not_add_managers_days(self):
        nov = ("01.11.2026", "30.11.2026")
        r = ingest([write_csv(self.dir, "m.csv", [row("D", "1,00", period=nov)])], self.store, RULES)
        self.assertEqual((r.monthly, r.days), (["m.csv"], set()))

    def test_full_months(self):
        from cvetopt.statements.pipeline import full_months
        self.assertEqual(full_months(date(2026, 10, 1), date(2026, 12, 1)), {(2026, 10), (2026, 11)})
        self.assertEqual(full_months(date(2026, 12, 1), date(2026, 12, 1)), set())
        self.assertEqual(full_months(date(2026, 12, 1), date(2026, 12, 31)), {(2026, 12)})

    def test_missing_days(self):
        ingest([write_csv(self.dir, "d.csv", [row("D", "1,00", day="02.11.2026")])], self.store, RULES)
        gaps = missing_days(self.store, RULES, date(2026, 11, 1), date(2026, 11, 3))
        self.assertEqual(gaps[ORG1_NAME], [date(2026, 11, 1), date(2026, 11, 3)])


@unittest.skipUnless((REAL / "expected.json").exists() and REAL_RULES.exists(),
                     "нет настоящих выписок/правил (только локально)")
class RealStatementsRegression(unittest.TestCase):
    """Контрольные цифры — в test/statements/expected.json (не в git)."""

    def test_control_numbers(self):
        exp = json.loads((REAL / "expected.json").read_text(encoding="utf-8"))
        rules = load_rules(REAL_RULES)
        with tempfile.TemporaryDirectory() as t, Store(Path(t) / "ops.sqlite") as store:
            ingest(sorted(REAL.glob("*.csv")) + sorted(REAL.glob("*.zip")), store, rules)
            for ym in exp.get("no_monthly", []):
                y, m = (int(x) for x in ym.split("-"))
                self.assertIsNone(rebuild_month(store, rules, y, m, Path(t)), ym)
            for ym, totals in exp["months"].items():
                y, m = (int(x) for x in ym.split("-"))
                res = rebuild_month(store, rules, y, m, Path(t))
                got = {f"{org}|{art}": v for (org, art), v in res.totals.items()}
                self.assertEqual(got, {k: Decimal(v) for k, v in totals.items()}, ym)
                self.assertEqual(res.unknown, [], ym)
            for day, n in exp["managers"].items():
                (_, got), = rebuild_managers_day(store, rules, date.fromisoformat(day), Path(t))
                self.assertEqual(got, n, day)



class JobTests(unittest.TestCase):
    """Прогон: письма из архива, не разобранные прошлым прогоном (сбой), не теряются."""

    def test_unprocessed_inbox_files_picked_up_once(self):
        import asyncio
        from unittest import mock
        from cvetopt.core.job_manager import job_manager
        from cvetopt.core.models import JobStatus
        from cvetopt.statements import job as sj

        with tempfile.TemporaryDirectory() as t:
            t = Path(t)
            p = sj.Paths(ROOT / "statements_rules.example.yaml", t / "ops.sqlite", t / "inbox",
                         t / "managers", t / "owner")
            p.inbox.mkdir()
            write_csv(p.inbox, "Выписка_40702810000000000001_30.11.2026.csv",
                      [row("C", "500,00", payer=("ИП Покупатель", "999999999999"))])

            def run():
                s = sj.RunSummary()
                async def go():
                    j = job_manager.create_job("statements")
                    await job_manager.schedule(j.id, sj.run_statements_job(j.id, mock.Mock(), summary=s))
                    return job_manager.get(j.id)
                with mock.patch.object(sj, "paths", return_value=p), \
                     mock.patch.object(sj, "fetch_statement_attachments", return_value=[]):
                    job = asyncio.run(go())
                self.assertEqual(job.status, JobStatus.completed, job.error)
                return s

            first, second = run(), run()
            self.assertEqual(first.new_operations, 1)
            self.assertEqual(len(first.managers_files), 1)
            self.assertEqual(second.new_operations, 0)
            self.assertEqual(second.managers_files, [])


if __name__ == "__main__":
    unittest.main()
