# -*- coding: utf-8 -*-
"""Тесты итогового xlsx: 10 колонок, заливки, колонка B, сноска, строки для монитора."""

import io
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import openpyxl  # noqa: E402

from bomprice import fx as fxmod, report  # noqa: E402

RATES = fxmod.Rates(usd_rub=84.0, usd_rub_cbr=80.0, markup=4.0, per_usd={}, at="2026-09-09")


def found(**kw):
    base = {"status": "FOUND", "pn": "BAS16H", "qty": 100, "manufacturer": "Nexperia",
            "distributor": "DigiKey", "distr_pn": "1727-BAS16HCT-ND", "resolved_mpn": "BAS16H,115",
            "moq": 1, "stock": 5000, "in_stock": True, "lead": None, "price_usd": 0.123,
            "llm_assisted": False}
    base.update(kw)
    return base


RFQ = {"status": "RFQ", "pn": "XYZ-1", "qty": 3, "manufacturer": "", "description": "XYZ-1"}


class TestWorkbook(unittest.TestCase):
    def _build(self, results):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "out.xlsx"
            buf = io.StringIO()
            with redirect_stdout(buf):
                report.write_results(results, path, RATES, ["DigiKey", "Mouser"])
            wb = openpyxl.load_workbook(path)
            return wb.active, buf.getvalue()

    def test_columns_and_monitor_lines(self):
        ws, out = self._build([found(), RFQ])
        self.assertEqual([c.value for c in ws[1]][:10], [h for h, _ in report.HEADERS])
        self.assertEqual(ws.cell(row=2, column=2).value, "BAS16H,115")       # колонка B: суффикс
        self.assertEqual(ws.cell(row=2, column=8).value, "In stock")
        self.assertAlmostEqual(ws.cell(row=2, column=10).value, round(0.123 * 84.0, 2))
        self.assertEqual(ws.cell(row=3, column=9).value, "RFQ")
        self.assertEqual(ws.cell(row=3, column=1).fill.fgColor.rgb[-6:], report.FILL_RFQ)
        self.assertIn("Найдено: 1 | RFQ: 1", out)
        self.assertIn("Готово:", out)

    def test_column_b_empty_when_same_pn(self):
        ws, _ = self._build([found(resolved_mpn="BAS-16H")])
        self.assertIsNone(ws.cell(row=2, column=2).value)

    def test_lead_text_variants(self):
        self.assertEqual(report.lead_text(found(in_stock=False, lead=1, stock=10)), "1 week")
        self.assertEqual(report.lead_text(found(in_stock=False, lead=6, stock=10)), "6 weeks")
        self.assertEqual(report.lead_text(found(in_stock=False, lead=None, stock=0)), "уточнить у поставщика")

    def test_footnote_mentions_moq_and_llm(self):
        text = report.footnote([found(moq=500), found(pn="A1", llm_assisted=True), RFQ], RATES, ["DigiKey"])
        self.assertIn("Найдено: 2 | RFQ: 1", text)
        self.assertIn("MOQ выше запрошенного", text)
        self.assertIn("BAS16H (MOQ 500)", text)
        self.assertIn("персиковым", text)
        self.assertIn("84.0000", text)

    def test_stock_block_and_alternatives(self):
        alts = [{"distributor": "DigiKey", "distr_pn": "DK-1", "moq": 1, "stock": 5000,
                 "in_stock": True, "lead": None, "price_usd": 6.0, "total_usd": 120.0},
                {"distributor": "Newark", "distr_pn": "NWK-1", "moq": 1, "stock": 0,
                 "in_stock": False, "lead": 10, "price_usd": 5.0, "total_usd": 100.0}]
        split = found(qty=30, price_usd=6.0, stock_avail=10, stock_dc="22+", stock_price_usd=2.0,
                      stock_price_rub=168.0, from_stock=10, to_buy=20, alternatives=alts)
        whole = found(distributor="Склад", source_id="warehouse", price_usd=2.0, price_rub=168.0,
                      stock_avail=100, stock_price_usd=2.0, stock_price_rub=168.0,
                      from_stock=100, to_buy=0, alternatives=alts[:1])
        ws, _ = self._build([split, whole, RFQ])
        heads = [c.value for c in ws[1]]
        self.assertEqual(len(heads), 10 + 6 + 3 * 7)
        self.assertEqual(heads[10], "Склад: доступно")
        self.assertEqual(heads[16], "Вариант 1: Distributor")
        k = 11                                                  # колонка K
        self.assertEqual([ws.cell(row=2, column=c).value for c in range(k, k + 6)],
                         [10, "22+", 2.0, 168.0, 10, 20])
        self.assertEqual(ws.cell(row=2, column=k).fill.fgColor.rgb[-6:], report.FILL_STOCK)
        self.assertEqual(ws.cell(row=2, column=17).value, "DigiKey")
        self.assertEqual(ws.cell(row=2, column=24).value, "Newark")
        self.assertEqual(ws.cell(row=2, column=28).value, "10 weeks")
        self.assertIsNone(ws.cell(row=2, column=31).value)      # третьего варианта нет
        self.assertEqual(ws.cell(row=3, column=5).value, "Склад")
        self.assertEqual(ws.cell(row=3, column=10).value, 168.0)   # рубли склада как есть
        self.assertEqual(ws.cell(row=3, column=1).fill.fgColor.rgb[-6:], report.FILL_STOCK)
        self.assertIsNone(ws.cell(row=4, column=k).value)       # у RFQ без склада блок пустой
        note = ws.cell(row=6, column=1).value
        self.assertIn("полностью закрыто позиций — 1, частично — 1", note)
        self.assertIn("Приоритет DigiKey/Mouser", note)

    def test_moq_footnote_uses_top_up_quantity(self):
        text = report.footnote([found(qty=30, moq=25, from_stock=10, to_buy=20, stock_avail=10)],
                               RATES, ["DigiKey"])
        self.assertIn("BAS16H (MOQ 25)", text)

    def test_llm_rows_are_peach(self):
        ws, _ = self._build([found(llm_assisted=True)])
        self.assertEqual(ws.cell(row=2, column=1).fill.fgColor.rgb[-6:], report.FILL_LLM)


if __name__ == "__main__":
    unittest.main(verbosity=2)
