# -*- coding: utf-8 -*-
"""Тесты регламента отбора (select.py) и сбора (collect.py) на заглушках площадок.

Запуск: python -m unittest discover tests   (из корня проекта)
"""

import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from bomprice import bomread, collect as collectmod, fx as fxmod, registry  # noqa: E402
from bomprice import select as selectmod  # noqa: E402

RATES = fxmod.Rates(usd_rub=84.0, usd_rub_cbr=80.0, markup=4.0,
                    per_usd={"EUR": 0.9, "GBP": 0.75}, at="2026-09-09")
CFG = {"accept_quality": ["exact", "mask", "suffix", "prefix_series"],
       "authorized_sellers": ["digikey", "mouser", "tti", "arrow"], "resolved_limit": 3}


def src(id="digikey", kind="franchise", **kw):
    base = dict(id=id, title=id.title(), url="https://x", tier="api", adapter="digikey",
                kind=kind, gives=["price", "stock"])
    base.update(kw)
    return registry.Source(**base)


DIGIKEY, MOUSER = src("digikey"), src("mouser", adapter="mouser")
NEWARK, TME = src("newark", adapter="farnell"), src("tme", adapter="tme")
OEM = src("oemsecrets", kind="aggregator", adapter="oemsecrets")
BY_ID = {s.id: s for s in (DIGIKEY, MOUSER, NEWARK, TME, OEM)}
PREF = dict(CFG, preferred_sources=["digikey", "mouser"])


def part(pn="Q 10,240-SS3", qty=300, mfr="Jauch"):
    return bomread.literal_part(1, pn, qty, mfr)


def offer(source="digikey", pn="Q10.240-SS3", mfr="Jauch", price=0.02, stock=1000, **kw):
    from bomprice import mpn as mpnmod, offer as offermod
    p = kw.pop("part", part())
    quality, delta = mpnmod.match_quality(p.mpn, pn, strict=True)
    rec = offermod.new(
        part_id=1, req_pn=p.mpn, req_qty=p.qty, source_id=source, source_title=source,
        seller=kw.pop("seller", source), seller_kind=kw.pop("seller_kind", "franchise"),
        offer_pn=pn, offer_mpn=pn, sku=kw.pop("sku", f"{source}-{pn}"), manufacturer=mfr,
        manufacturer_match=mpnmod.manufacturer_match(p.manufacturer, mfr),
        match_quality=quality, match_delta=delta, stock_qty=stock, moq=kw.pop("moq", 1),
        lead_time_days=kw.pop("lead_days", None),
        price_breaks=kw.pop("breaks", [{"qty": 1, "price": price}]),
        currency=kw.pop("currency", "USD"), variant="exact")
    rec.update(kw)
    return rec


class TestMoq(unittest.TestCase):
    """Сравнивается стоимость закупки (цена × реальное количество), а не цена за штуку.
    DigiKey отдаёт каждую упаковку отдельным предложением: катушка 2500 шт дешевле
    за штуку, но при запросе 2 шт покупать 2500 невыгодно."""

    def _pair(self, p):
        reel = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="REEL", stock=2500,
                     moq=2500, packaging="Tape & Reel (TR)",
                     breaks=[{"qty": 2500, "price": 3.28625}])
        cut = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="CUT", stock=2500,
                    moq=1, packaging="Cut Tape (CT)",
                    breaks=[{"qty": 1, "price": 5.66}, {"qty": 10, "price": 5.03},
                            {"qty": 100, "price": 4.20}])
        return reel, cut

    def test_cut_tape_beats_cheaper_reel_when_qty_below_moq(self):
        p = part("LT3014ES5", 2, "Analog Devices")
        reel, cut = self._pair(p)
        result = selectmod.best([reel, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "CUT")
        self.assertEqual(result["moq"], 1)
        self.assertEqual(result["price_usd"], 5.66)
        self.assertEqual(result["order_qty"], 2)
        self.assertEqual(result["total_usd"], 11.32)
        self.assertFalse(result["min_not_met"])

    def test_reel_taken_only_when_it_is_the_only_offer(self):
        p = part("LT3014ES5", 2, "Analog Devices")
        reel, _cut = self._pair(p)
        result = selectmod.best([reel], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "REEL")
        self.assertEqual(result["moq"], 2500)
        self.assertEqual(result["order_qty"], 2500)
        self.assertTrue(result["min_not_met"])

    def test_reel_wins_when_qty_covers_its_moq(self):
        p = part("LT3014ES5", 3000, "Analog Devices")
        reel, cut = self._pair(p)
        cut["stock_qty"] = 5000
        reel["stock_qty"] = 5000
        result = selectmod.best([reel, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "REEL")

    def test_total_cost_example_300_pcs(self):
        """300 шт: катушка $4 от 500 (2000) проигрывает Cut Tape $6 (1800);
        катушка $3 от 500 (1500) выигрывает, закупка 500 шт."""
        p = part("LT3014ES5", 300, "Analog Devices")
        cut = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="CUT", stock=5000,
                    moq=1, breaks=[{"qty": 1, "price": 6.0}])
        reel4 = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="REEL", stock=5000,
                      moq=500, breaks=[{"qty": 500, "price": 4.0}])
        result = selectmod.best([reel4, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "CUT")
        self.assertEqual(result["total_usd"], 1800.0)
        reel3 = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="REEL", stock=5000,
                      moq=500, breaks=[{"qty": 500, "price": 3.0}])
        result = selectmod.best([reel3, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "REEL")
        self.assertEqual(result["order_qty"], 500)
        self.assertEqual(result["moq"], 500)
        self.assertEqual(result["total_usd"], 1500.0)
        self.assertTrue(result["min_not_met"])

    def test_availability_counts_for_order_qty(self):
        """Наличие считается под количество закупки: катушка со складом 2500 при
        запросе 2 шт «в наличии», и по регламенту она обходит Cut Tape под заказ."""
        p = part("LT3014ES5", 2, "Analog Devices")
        reel, cut = self._pair(p)
        cut["stock_qty"] = 0
        cut["lead_time_days"] = 70
        result = selectmod.best([reel, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "REEL")
        self.assertTrue(result["in_stock"])

    def test_order_multiple_counts_as_moq_and_rounds_up(self):
        """Mouser/TME/Farnell: MOQ 1, но кратность 2500 — минимум 2500;
        кратность 250 при запросе 300 — закупка 500."""
        p = part("LT3014ES5", 2, "Analog Devices")
        reel = offer("mouser", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="REEL",
                     stock=5000, moq=1, order_multiple=2500, breaks=[{"qty": 1, "price": 3.0}])
        cut = offer("mouser", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="CUT",
                    moq=1, order_multiple=1, breaks=[{"qty": 1, "price": 6.08}])
        result = selectmod.best([reel, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "CUT")
        self.assertEqual(selectmod.best([reel], p, RATES, BY_ID, CFG)["moq"], 2500)
        p = part("LT3014ES5", 300, "Analog Devices")
        tray = offer("mouser", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="TRAY",
                     stock=5000, moq=1, order_multiple=250, breaks=[{"qty": 1, "price": 3.0}])
        result = selectmod.best([tray], p, RATES, BY_ID, CFG)
        self.assertEqual(result["order_qty"], 500)
        self.assertEqual(result["total_usd"], 1500.0)

    def test_low_break_above_qty_counts_as_moq(self):
        p = part("LT3014ES5", 2, "Analog Devices")
        only_break = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="B",
                           moq=1, breaks=[{"qty": 500, "price": 1.0}])
        cut = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="CUT",
                    moq=1, breaks=[{"qty": 1, "price": 5.0}])
        result = selectmod.best([only_break, cut], p, RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "CUT")
        self.assertEqual(selectmod.best([only_break], p, RATES, BY_ID, CFG)["moq"], 500)

    def test_price_break_reached_by_order_qty(self):
        """Если минимум заказа поднимает закупку до 500, цена берётся по брекету 500."""
        p = part("LT3014ES5", 300, "Analog Devices")
        rec = offer(pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="X", stock=5000,
                    moq=500, breaks=[{"qty": 1, "price": 6.0}, {"qty": 500, "price": 4.0}])
        result = selectmod.best([rec], p, RATES, BY_ID, CFG)
        self.assertEqual(result["price_usd"], 4.0)
        self.assertEqual(result["break_qty"], 500)


class TestPreferredSources(unittest.TestCase):
    """DigiKey/Mouser выигрывают при любой цене, но только когда всё количество в наличии
    и MOQ не выше запроса."""

    def _offers(self, p, **dk):
        newark = offer("newark", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="NWK",
                       stock=5000, breaks=[{"qty": 1, "price": 5.0}])
        digikey = offer("digikey", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="DK",
                        stock=dk.pop("stock", 5000), moq=dk.pop("moq", 1),
                        breaks=dk.pop("breaks", [{"qty": 1, "price": 9.0}]), **dk)
        return newark, digikey

    def test_digikey_in_stock_beats_cheaper_newark(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.best(list(self._offers(p)), p, RATES, BY_ID, PREF)
        self.assertEqual(result["distr_pn"], "DK")
        self.assertEqual(selectmod.best(list(self._offers(p)), p, RATES, BY_ID, CFG)["distr_pn"], "NWK")

    def test_cheaper_of_digikey_and_mouser_wins(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        newark, digikey = self._offers(p)
        mouser = offer("mouser", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="MSR",
                       stock=5000, breaks=[{"qty": 1, "price": 8.0}])
        self.assertEqual(selectmod.best([newark, digikey, mouser], p, RATES, BY_ID, PREF)["distr_pn"], "MSR")

    def test_no_priority_when_digikey_lacks_full_quantity(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.best(list(self._offers(p, stock=10)), p, RATES, BY_ID, PREF)
        self.assertEqual(result["distr_pn"], "NWK")

    def test_no_priority_when_digikey_moq_above_request(self):
        p = part("LT3014ES5", 2, "Analog Devices")
        offers = self._offers(p, moq=2500, breaks=[{"qty": 2500, "price": 3.0}])
        self.assertEqual(selectmod.best(list(offers), p, RATES, BY_ID, PREF)["distr_pn"], "NWK")

    def test_aggregator_seller_digikey_is_preferred(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        newark, _dk = self._offers(p)
        agg = offer("oemsecrets", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="AGG",
                    seller="DigiKey Electronics", seller_kind="franchise", stock=5000,
                    breaks=[{"qty": 1, "price": 9.0}])
        self.assertEqual(selectmod.best([newark, agg], p, RATES, BY_ID, PREF)["distr_pn"], "AGG")

    def test_three_alternatives_from_different_distributors(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        newark, digikey = self._offers(p)
        dk_reel = offer("digikey", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="DK-REEL",
                        stock=5000, moq=2500, breaks=[{"qty": 2500, "price": 3.0}])
        mouser = offer("mouser", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="MSR",
                       stock=0, lead_days=70, breaks=[{"qty": 1, "price": 4.0}])
        tme = offer("tme", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="TME",
                    stock=5000, breaks=[{"qty": 1, "price": 6.0}])
        result = selectmod.best([newark, digikey, dk_reel, mouser, tme], p, RATES, BY_ID, PREF)
        alts = result["alternatives"]
        self.assertEqual([a["distr_pn"] for a in alts], ["DK", "NWK", "TME"])
        self.assertEqual(alts[0]["total_usd"], 270.0)
        self.assertEqual(alts[1]["distributor"], "Newark")


class TestWarehouseDecision(unittest.TestCase):
    """Склад против API: по стоимости, без приоритета площадок. RATES: 84 ₽ за $."""

    def _api(self, p, price=5.0, **kw):
        return offer("digikey", pn="LT3014ES5#TRPBF", mfr="Analog Devices", part=p, sku="DK",
                     stock=kw.pop("stock", 5000), moq=kw.pop("moq", 1),
                     breaks=kw.pop("breaks", [{"qty": 1, "price": price}]), **kw)

    def _stock(self, avail, price_rub=168.0):
        return {"pn": "LT3014ES5#TRPBF", "quality": "suffix", "manufacturer": "Analog Devices",
                "avail": avail, "price_rub": price_rub, "dc": "22+"}

    def test_no_stock_behaves_like_best(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.decide([self._api(p)], p, None, RATES, BY_ID, PREF)
        self.assertEqual((result["distr_pn"], result["from_stock"], result["to_buy"]), ("DK", 0, 30))
        self.assertNotIn("stock_avail", result)

    def test_cheaper_stock_covers_whole_position(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.decide([self._api(p)], p, self._stock(100), RATES, BY_ID, PREF)   # $2 < $5
        self.assertEqual(result["source_id"], selectmod.WAREHOUSE_ID)
        self.assertEqual(result["distributor"], "Склад")
        self.assertEqual((result["from_stock"], result["to_buy"]), (30, 0))
        self.assertEqual((result["price_usd"], result["price_rub"]), (2.0, 168.0))
        self.assertEqual(result["alternatives"][0]["distr_pn"], "DK")      # API виден для сравнения

    def test_stock_loses_to_cheaper_api_but_stays_visible(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.decide([self._api(p, price=1.0)], p, self._stock(100), RATES, BY_ID, PREF)
        self.assertEqual(result["distr_pn"], "DK")
        self.assertEqual((result["from_stock"], result["to_buy"]), (0, 30))
        self.assertEqual((result["stock_avail"], result["stock_price_rub"]), (100, 168.0))

    def test_shortage_tops_up_through_api_priced_for_remainder(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        api = self._api(p, breaks=[{"qty": 1, "price": 6.0}, {"qty": 25, "price": 5.0}])
        result = selectmod.decide([api], p, self._stock(10), RATES, BY_ID, PREF)
        # склад 10 × $2 + API 20 × $6 = 140 < всё через API 30 × $5 = 150
        self.assertEqual((result["from_stock"], result["to_buy"]), (10, 20))
        self.assertEqual((result["distr_pn"], result["price_usd"], result["order_qty"]), ("DK", 6.0, 20))
        self.assertEqual(result["qty"], 30)
        self.assertEqual(result["status"], "FOUND")

    def test_moq_makes_all_api_cheaper_than_split(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        reel = self._api(p, moq=500, breaks=[{"qty": 500, "price": 0.1}])   # 500 шт = $50 при любом остатке
        result = selectmod.decide([reel], p, self._stock(10), RATES, BY_ID, PREF)
        self.assertEqual((result["from_stock"], result["to_buy"]), (0, 30))

    def test_partial_stock_with_api_rfq(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.decide([], p, self._stock(10), RATES, BY_ID, PREF)
        self.assertEqual(result["status"], "RFQ")
        self.assertEqual((result["from_stock"], result["to_buy"], result["qty"]), (10, 20, 30))

    def test_stock_without_price_is_taken_without_comparison(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        result = selectmod.decide([self._api(p, price=0.01)], p, self._stock(100, None), RATES, BY_ID, PREF)
        self.assertEqual(result["source_id"], selectmod.WAREHOUSE_ID)
        self.assertIsNone(result["price_usd"])

    def test_availability_first_in_stock_warehouse_beats_backordered_api(self):
        p = part("LT3014ES5", 30, "Analog Devices")
        api = self._api(p, price=1.0, stock=0, lead_days=70)
        result = selectmod.decide([api], p, self._stock(100), RATES, BY_ID, PREF)
        self.assertEqual(result["source_id"], selectmod.WAREHOUSE_ID)


class TestAcceptance(unittest.TestCase):
    def test_rejects_other_manufacturer(self):
        wrong = offer(pn="WRONG-1", mfr="Yageo", price=0.01)
        right = offer(pn="Q10.240-SS3", mfr="Jauch", price=0.02, sku="RIGHT-1")
        result = selectmod.best([wrong, right], part(), RATES, BY_ID, CFG)
        self.assertEqual(result["status"], "FOUND")
        self.assertEqual(result["distr_pn"], "RIGHT-1")
        self.assertEqual(result["manufacturer"], "Jauch")

    def test_partial_match_is_rfq(self):
        p = part("LM358", 10, "Texas Instruments")
        rec = offer(pn="LM358DR", mfr="Texas Instruments", part=p)
        self.assertEqual(rec["match_quality"], "partial")
        result = selectmod.best([rec], p, RATES, BY_ID, CFG)
        self.assertEqual(result["status"], "RFQ")
        self.assertIn("артикул", result["reason"])

    def test_mask_and_packaging_suffix_accepted(self):
        p = part("DLC70B8R2CW501Xx", 100, "Dalicap")
        rec = offer(pn="DLC70B8R2CW501XT", mfr="Dalicap", part=p)
        self.assertEqual(selectmod.best([rec], p, RATES, BY_ID, CFG)["resolved_mpn"], "DLC70B8R2CW501XT")
        p = part("CR0805-JW-390E", 100, "Bourns")
        rec = offer(pn="CR0805-JW-390ELF", mfr="Bourns", part=p)
        self.assertEqual(selectmod.best([rec], p, RATES, BY_ID, CFG)["status"], "FOUND")

    def test_aggregator_seller_filter(self):
        broker = offer(source="oemsecrets", seller="Some Broker Ltd", seller_kind="broker")
        authorized = offer(source="oemsecrets", seller="TTI Europe", seller_kind="broker", sku="tti-1")
        result = selectmod.best([broker, authorized], part(), RATES, BY_ID, CFG)
        self.assertEqual(result["status"], "FOUND")
        self.assertEqual(result["distributor"], "TTI Europe")

    def test_aggregator_without_manufacturer_needs_exact(self):
        p = part("BAS16H", 100, "Nexperia")
        exact = offer(source="oemsecrets", seller="Mouser", pn="BAS16H", mfr="", part=p)
        suffix = offer(source="oemsecrets", seller="Mouser", pn="BAS16H,115", mfr="", part=p, sku="s2")
        self.assertTrue(selectmod.acceptable(exact, p, OEM, CFG)[0])
        self.assertFalse(selectmod.acceptable(suffix, p, OEM, CFG)[0])

    def test_merged_brands_match(self):
        p = part("LT1763CS8#PBF", 10, "Linear Technology")
        rec = offer(pn="LT1763CS8#PBF", mfr="Analog Devices Inc.", part=p)
        self.assertEqual(selectmod.best([rec], p, RATES, BY_ID, CFG)["status"], "FOUND")


class TestBestChoice(unittest.TestCase):
    def test_stock_beats_price(self):
        cheap_no_stock = offer(price=0.01, stock=0, sku="a")
        pricier_in_stock = offer(source="mouser", price=0.02, stock=500, sku="b")
        result = selectmod.best([cheap_no_stock, pricier_in_stock], part(), RATES, BY_ID, CFG)
        self.assertEqual(result["distr_pn"], "b")
        self.assertTrue(result["in_stock"])

    def test_equal_price_prefers_bigger_stock(self):
        a = offer(price=0.02, stock=400, sku="a")
        b = offer(source="mouser", price=0.02, stock=9000, sku="b")
        self.assertEqual(selectmod.best([a, b], part(), RATES, BY_ID, CFG)["distr_pn"], "b")

    def test_price_break_and_foreign_currency(self):
        rec = offer(currency="EUR", breaks=[{"qty": 1, "price": 0.9}, {"qty": 100, "price": 0.45}], stock=10)
        result = selectmod.best([rec], part(), RATES, BY_ID, CFG)
        self.assertAlmostEqual(result["price_usd"], 0.5, places=4)
        self.assertFalse(result["in_stock"])

    def test_lead_weeks_only_when_not_in_stock(self):
        rec = offer(stock=10, lead_days=70)
        self.assertEqual(selectmod.best([rec], part(), RATES, BY_ID, CFG)["lead"], 10)
        rec = offer(stock=1000, lead_days=70)
        self.assertIsNone(selectmod.best([rec], part(), RATES, BY_ID, CFG)["lead"])

    def test_moq_kept_for_footnote(self):
        rec = offer(moq=500)
        result = selectmod.best([rec], part(), RATES, BY_ID, CFG)
        self.assertEqual(result["moq"], 500)


class TestCollect(unittest.TestCase):
    def test_variants_stop_at_first_hit_and_resolution_pass(self):
        p = part("BAS16H", 100, "Nexperia")
        calls = []

        def fake_adapter(src, query):
            calls.append((src.id, query))
            if query == "BAS16H":
                return [{"offer_mpn": "BAS16H,115", "manufacturer": "Nexperia", "stock_qty": 100,
                         "price_breaks": [{"qty": 1, "price": 0.05}]}], {}
            return [], {}

        stats = collectmod.Stats()
        with patch.object(collectmod.adapters, "get", return_value=fake_adapter):
            offers = collectmod.collect_with_resolution(p, [DIGIKEY], stats, {"exact", "suffix"},
                                                        use_cache=False, log=lambda *_: None)
        self.assertEqual(len(offers), 1)
        self.assertEqual(offers[0]["match_quality"], "suffix")
        # первый вариант дал результат — второй не спрашивали; затем повтор найденным точным p/n
        self.assertEqual(calls, [("digikey", "BAS16H"), ("digikey", "BAS16H,115")])

    def test_adapter_error_does_not_break_run(self):
        def boom(src, query):
            raise RuntimeError("HTTP 500")

        stats = collectmod.Stats()
        with patch.object(collectmod.adapters, "get", return_value=boom):
            offers = collectmod.collect_part(part(), [DIGIKEY], stats, use_cache=False,
                                             log=lambda *_: None)
        self.assertEqual(offers, [])
        self.assertEqual(stats.errors, 1)
        self.assertIn("HTTP 500", stats.by_source["digikey"]["error_text"])

    def test_tme_alt_symbols_pick_best(self):
        p = part("LT1763CS8#PBF", 5, "Analog Devices")
        raw = {"offer_mpn": "LT1763CS8", "alt_mpns": ["LT1763CS8#PBF", "LT1763CS8#TRPBF"],
               "manufacturer": "Analog Devices", "price_breaks": [{"qty": 1, "price": 1}]}
        rec = collectmod._finalize(raw, p, src("tme", adapter="tme"), "exact", "ref")
        self.assertEqual(rec["offer_pn"], "LT1763CS8#PBF")
        self.assertEqual(rec["match_quality"], "exact")


if __name__ == "__main__":
    unittest.main(verbosity=2)
