# -*- coding: utf-8 -*-
"""Тесты чтения собственного склада (warehouse.py): шапка, бронь, сопоставление артикула."""

import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import openpyxl  # noqa: E402

from bomprice import bomread, warehouse  # noqa: E402

ACCEPT = {"exact", "mask", "suffix", "prefix_series"}
HEAD = ["No", "№", "Код", "Товарная группа", "Наименование", "P/N (СТАРОЕ)", "Производитель",
        "P/N для МП", "Кол-во", "DC", "Цена руб. с НДС", "Сумма", "БРОНЬ", "Доступное кол-во",
        "Комментарии"]


def row(pn, mfr, qty, price, reserve=None, avail="auto", dc="22+", old=None):
    if avail == "auto":
        avail = qty - (reserve or 0)
    return [1, 1, "ЧЧ-1", "Группа", "Микросхема", old if old is not None else pn + " / ", mfr, pn,
            qty, dc, price, (price or 0) * qty, reserve, avail, None]


def part(pn, qty=10, mfr="Qorvo"):
    return bomread.literal_part(1, pn, qty, mfr)


class TestWarehouse(unittest.TestCase):
    def _load(self, rows, extra_sheet=True, title_rows=0):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        path = Path(tmp.name) / "Склад.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Инвентаризация"
        for _ in range(title_rows):
            ws.append(["Остатки на дату"])
        ws.append(HEAD)
        for r in rows:
            ws.append(r)
        if extra_sheet:
            other = wb.create_sheet("Договор МПП")
            other.append(["Товары (работы, услуги)", "Кол-во", "DC"])
            other.append(["Микросхема TGL2767 Qorvo", 999, 24])
        wb.save(path)
        return warehouse.load(path)

    def test_header_found_below_title_and_second_sheet_ignored(self):
        wh = self._load([row("TGL2767", "Qorvo", 100, 3915.9)], title_rows=2)
        self.assertEqual(wh.sheet, "Инвентаризация")
        hit = wh.lookup(part("TGL2767"), ACCEPT)
        self.assertEqual((hit["avail"], hit["price_rub"], hit["dc"]), (100, 3915.9, "22+"))

    def test_reserve_reduces_available_and_zero_rows_dropped(self):
        wh = self._load([row("TGL2767", "Qorvo", 100, 10.0, reserve=30),
                         row("ABC1234", "Qorvo", 5, 10.0, reserve=5)])
        self.assertEqual(wh.lookup(part("TGL2767"), ACCEPT)["avail"], 70)
        self.assertIsNone(wh.lookup(part("ABC1234"), ACCEPT))

    def test_available_computed_when_column_empty(self):
        wh = self._load([row("TGL2767", "Qorvo", 100, 10.0, reserve=40, avail=None)])
        self.assertEqual(wh.lookup(part("TGL2767"), ACCEPT)["avail"], 60)

    def test_packaging_suffix_matches_analog_does_not(self):
        wh = self._load([row("LT3014ES5#TRPBF", "Analog Devices", 50, 300.0),
                         row("LM358DR", "Texas Instruments", 50, 20.0)])
        hit = wh.lookup(part("LT3014ES5", mfr="Analog Devices"), ACCEPT)
        self.assertEqual((hit["pn"], hit["quality"]), ("LT3014ES5#TRPBF", "suffix"))
        self.assertIsNone(wh.lookup(part("LM358", mfr="Texas Instruments"), ACCEPT))

    def test_other_manufacturer_rejected_and_missing_bom_brand(self):
        wh = self._load([row("TGL2767", "Qorvo", 100, 10.0)])
        self.assertIsNone(wh.lookup(part("TGL2767", mfr="Texas Instruments"), ACCEPT))
        self.assertIsNone(wh.lookup(part("TGL2767", mfr=""), ACCEPT))

    def test_rows_of_one_part_are_summed_with_weighted_price(self):
        wh = self._load([row("TGL2767", "Qorvo", 100, 10.0, dc="22+"),
                         row("TGL2767", "Qorvo", 300, 20.0, dc="24+"),
                         row("TGL2767", "Qorvo", 50, None, dc="24+")])
        hit = wh.lookup(part("TGL2767"), ACCEPT)
        self.assertEqual(hit["avail"], 450)
        self.assertEqual(hit["price_rub"], 17.5)            # (100×10 + 300×20) / 400
        self.assertEqual(hit["dc"], "22+, 24+")
        self.assertEqual(hit["rows"], 3)

    def test_old_pn_column_and_slash_inside_part_number(self):
        wh = self._load([row("VL-1220/HFN", "Panasonic", 10, 729.0, old="VL-1220/HFN "),
                         row("NEWNAME-100", "Qorvo", 7, 5.0, old="OLDNAME-100 / OLDNAME-200")])
        self.assertEqual(wh.lookup(part("VL-1220/HFN", mfr="Panasonic"), ACCEPT)["avail"], 10)
        self.assertEqual(wh.lookup(part("OLDNAME-200"), ACCEPT)["avail"], 7)

    def test_missing_file_and_missing_header(self):
        with self.assertRaises(FileNotFoundError):
            warehouse.load(Path("нет_такого_склада.xlsx"))
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        path = Path(tmp.name) / "x.xlsx"
        wb = openpyxl.Workbook()
        wb.active.append(["Артикул", "Цена"])
        wb.save(path)
        with self.assertRaises(ValueError):
            warehouse.load(path)


if __name__ == "__main__":
    unittest.main(verbosity=2)
