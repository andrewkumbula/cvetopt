"""Гипсофила Эквадора: метка в PDF накладной → отдельная строка в «АВБ перелеты»."""

import asyncio
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

import xlrd
import xlwt

from cvetopt.auto_new_xls import (
    FlightFillRow,
    apply_balance_flights,
    total_counts_gypsophila,
)
from cvetopt.core.settings import BalanceAutoConfig, BalanceAutoGypsophilaConfig
from cvetopt.scrapers.awb_pdf import check_gypsophila, classify_awb_text, pdf_text

MARK = "B-GYP.LATIN"
GYP_TEXT = "NOTIFY\nB-GYP.LATIN\nFRESH CUT FLOWERS2 24 25 AS AGREED"
MAIN_TEXT = "NOTIFY\nB-LATIN\nFRESH CUT FLOWERS20 500 490 AS AGREED"


def make_pdf(text: str) -> bytes:
    lines = "".join(f"({ln}) Tj 0 -14 Td " for ln in text.split("\n"))
    stream = f"BT /F1 12 Tf 72 700 Td {lines}ET".encode()
    objs = [
        b"<</Type/Catalog/Pages 2 0 R>>",
        b"<</Type/Pages/Kids[3 0 R]/Count 1>>",
        b"<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R/Resources<</Font<</F1 5 0 R>>>>>>",
        b"<</Length %d>>stream\n%s\nendstream" % (len(stream), stream),
        b"<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>",
    ]
    out, offs = b"%PDF-1.4\n", []
    for i, o in enumerate(objs, 1):
        offs.append(len(out))
        out += b"%d 0 obj" % i + o + b"endobj\n"
    xref = len(out)
    out += b"xref\n0 6\n0000000000 65535 f \n" + b"".join(b"%010d 00000 n \n" % o for o in offs)
    return out + b"trailer<</Size 6/Root 1 0 R>>\nstartxref\n%d\n%%%%EOF" % xref


class AwbTextTests(unittest.TestCase):
    def test_gypsophila_and_main(self):
        self.assertTrue(classify_awb_text(GYP_TEXT, 25, MARK).is_gypsophila)
        main = classify_awb_text(MAIN_TEXT, 490, MARK)
        self.assertEqual((main.is_gypsophila, main.problem), (False, ""))

    def test_marker_split_and_lowercase(self):
        self.assertTrue(classify_awb_text(GYP_TEXT.replace("GYP.", "gyp.\n"), 25, MARK).is_gypsophila)

    def test_doubt_is_a_problem_not_a_guess(self):
        for text, weight in ((GYP_TEXT, 490), ("B-GYP.LATIN", 25), ("  \n ", 25)):
            v = classify_awb_text(text, weight, MARK)
            self.assertFalse(v.is_gypsophila)
            self.assertTrue(v.problem)

    def test_real_pdf_bytes(self):
        self.assertTrue(classify_awb_text(pdf_text(make_pdf(GYP_TEXT)), 25, MARK).is_gypsophila)


class FetchTests(unittest.TestCase):
    def check(self, body=b"", ok=True, status=200, href="/f.pdf", error=None):
        async def get(url, timeout):
            if error:
                raise error

            async def read():
                return body

            return SimpleNamespace(ok=ok, status=status, body=read)

        page = SimpleNamespace(
            url="https://example.test/balance", context=SimpleNamespace(request=SimpleNamespace(get=get))
        )
        return asyncio.run(check_gypsophila(page, href, 25, BalanceAutoGypsophilaConfig()))

    def test_ok(self):
        self.assertTrue(self.check(make_pdf(GYP_TEXT)).is_gypsophila)

    def test_failures_never_raise(self):
        for kw in (
            {"href": None},
            {"body": b"<html>login</html>"},
            {"body": b"%PDF-broken"},
            {"error": TimeoutError()},
            {"body": b"", "ok": False, "status": 500},
        ):
            v = self.check(**kw)
            self.assertFalse(v.is_gypsophila)
            self.assertTrue(v.problem, kw)


class WorkbookTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.path = Path(temp.name) / "Auto_new.xls"
        wb = xlwt.Workbook()
        ws = wb.add_sheet("АВБ перелеты")
        for r in (14, 15, 16):  # остатки прошлого прогона
            ws.write(r, 10, 111)
            ws.write(r, 13, 222)
        ws.write(20, 10, 99)
        ws.write(20, 13, 98)
        wb.save(str(self.path))
        self.main = FlightFillRow("ecuador", 490, "36900000001", 2450)
        self.gyp = FlightFillRow("ecuador", 25, "36900000001", 125, gypsophila=True)

    def run_fill(self, flights, enabled=True):
        cfg = BalanceAutoConfig(excel_engine="xlwt", gypsophila={"enabled": enabled})
        notes = apply_balance_flights(self.path, cfg, flights)[4]
        sh = xlrd.open_workbook(str(self.path)).sheet_by_index(0)

        def cell(ref_row, col):
            try:
                return sh.cell_value(ref_row - 1, col)
            except IndexError:
                return ""

        return {f"{n}{r}": cell(r, c) for r in (15, 16, 17, 21) for n, c in (("K", 10), ("N", 13))}, notes

    def test_example_from_spec(self):
        got, notes = self.run_fill([self.gyp, self.main])
        self.assertEqual(
            got,
            {"K15": 490, "N15": 2450, "K16": "", "N16": "", "K17": "", "N17": "", "K21": 25, "N21": 125},
        )
        self.assertFalse([n for n in notes if "ВНИМАНИЕ" in n])

    def test_several_are_summed_and_repeat_is_stable(self):
        flights = [self.main, self.gyp, FlightFillRow("ecuador", 10, "36900000001", 50, True)]
        first, _ = self.run_fill(flights)
        self.assertEqual((first["K21"], first["N21"]), (35, 175))
        self.assertEqual(self.run_fill(flights)[0], first)

    def test_week_without_gypsophila_clears_old_values(self):
        got, _ = self.run_fill([self.main])
        self.assertEqual((got["K21"], got["N21"]), ("", ""))

    def test_disabled_works_as_before(self):
        got, _ = self.run_fill([self.main, self.gyp], enabled=False)
        self.assertEqual((got["K15"], got["K16"], got["K21"]), (490, 25, 99))

    def test_own_awb_is_warned(self):
        _, notes = self.run_fill([self.main, FlightFillRow("ecuador", 25, "12300000009", 125, True)])
        self.assertTrue([n for n in notes if "Транспорт трак" in n and "ВНИМАНИЕ" in n])

    def test_total_formula_check(self):
        self.assertFalse(total_counts_gypsophila("=SUM(K15:K19)", "K21"))
        self.assertTrue(total_counts_gypsophila("=SUM(K15:K19)+K21", "K21"))
        self.assertTrue(total_counts_gypsophila("=SUM($K$15:$K$21)", "K21"))
        self.assertFalse(total_counts_gypsophila("515", "K21"))


if __name__ == "__main__":
    unittest.main()
