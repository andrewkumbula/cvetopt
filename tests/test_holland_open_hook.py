"""Workbook_Open в «Голландии»: модуль книги ищем по её CodeName.

В русском Excel он называется «ЭтаКнига» — по имени ThisWorkbook его нет,
и Excel отвечает «Subscript out of range»."""

import unittest
from types import SimpleNamespace

from cvetopt.invoice.holland_markers import _ensure_workbook_open_hook


class _Module:
    def __init__(self):
        self.code = ""

    @property
    def CountOfLines(self):
        return len(self.code.splitlines())

    def Lines(self, start, count):
        return self.code

    def AddFromString(self, text):
        self.code += text


class OpenHookTests(unittest.TestCase):
    def test_russian_excel_module_name(self):
        module = _Module()
        components = {"ЭтаКнига": SimpleNamespace(CodeModule=module)}

        def vb_components(name):
            if name not in components:
                raise KeyError("Subscript out of range")
            return components[name]

        wb = SimpleNamespace(api=SimpleNamespace(
            CodeName="ЭтаКнига",
            VBProject=SimpleNamespace(VBComponents=vb_components),
        ))
        _ensure_workbook_open_hook(wb)
        self.assertIn("Workbook_Open", module.code)

        _ensure_workbook_open_hook(wb)  # второй раз не дублирует
        self.assertEqual(module.code.count("Workbook_Open"), 1)


if __name__ == "__main__":
    unittest.main()
