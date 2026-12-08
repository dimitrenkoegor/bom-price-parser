"""Регламент отбора одного предложения на позицию. Единственный источник правды.

Правила — .agents/rules/price-selection.md и part-matching.md; параметры —
[selection] в config/settings.toml:
  1. нет артикула или производителя → RFQ (сюда такие позиции не доходят);
  2. артикул принимается при match_quality ∈ accept_quality (exact, mask,
     suffix, prefix_series) — аналоги и «частичные» совпадения отвергаются;
  3. производитель обязан совпасть (с учётом поглощений); предложение без поля
     производителя принимается только при exact;
  4. продавец — только авторизованный: франшизные API по типу площадки,
     агрегаторы — по отметке площадки и/или списку authorized_sellers
     (authorization в секции площадки, напр. [oemsecrets]);
  5. количество закупки — запрошенное, но не меньше MOQ, кратности заказа и
     нижнего ценового брекета; цена — по брекету при этом количестве, не-USD
     переводится в USD;
  6. лучший — три ступени: (0) DigiKey/Mouser (preferred_sources), у которых всё
     количество закупки в наличии и MOQ не выше запроса; (1) остальные предложения
     в наличии; (2) под заказ. Внутри ступени — минимальная стоимость закупки
     (цена × количество закупки), при равной — меньшая цена за штуку, затем
     больший склад. Так при запросе 300 шт Cut Tape по $6 (1800) побеждает
     катушку по $4 от 500 шт (2000), а катушка по $3 от 500 шт (1500) — Cut Tape;
  7. MOQ выше запроса — не отказ, а пометка в сноске: в отчёт идёт реальный
     минимум заказа;
  8. в результат кладутся alternatives — лучшее предложение каждого из трёх
     разных дистрибьюторов в том же порядке (первое = выбранное);
  9. собственный склад (warehouse.py) сравнивается с API по стоимости, без
     приоритета площадок — decide(): «всё через API» против «сколько есть со
     склада + остаток через API».
"""

from __future__ import annotations

import dataclasses
import math

from . import fx as fxmod
from . import mpn as mpnmod
from . import offer as offermod
from . import registry, store

DEFAULT_ACCEPT = ("exact", "mask", "suffix", "prefix_series")


def config() -> dict:
    return store.settings().get("selection", {})


def accept_set(cfg: dict | None = None) -> set[str]:
    return set((cfg or config()).get("accept_quality") or DEFAULT_ACCEPT)


AUTH_MODES = ("api", "list", "both")


def authorization_mode(src: registry.Source | None) -> str:
    """Как проверять авторизацию продавца агрегатора — authorization в [<id>] settings.toml:
    api — отметка самой площадки (seller_kind = franchise), list — authorized_sellers,
    both — обе сразу. Без настройки — list (у oemsecrets умолчание api, store.SOURCE_DEFAULTS)."""
    if src is None:
        return "list"
    mode = str(store.source_settings(src.id).get("authorization") or "list").strip().lower()
    if mode not in AUTH_MODES:
        raise SystemExit(f"[{src.id}] authorization = {mode!r}: допустимо {', '.join(AUTH_MODES)}")
    return mode


def seller_allowed(rec: dict, src: registry.Source | None, cfg: dict) -> bool:
    """Франшизный API — авторизован по определению; агрегатор — по отметке площадки
    и/или по имени продавца (authorization_mode)."""
    if src is not None and src.kind == "franchise":
        return True
    seller = (rec.get("seller") or "").lower()
    listed = any(name.lower() in seller for name in cfg.get("authorized_sellers") or [])
    flagged = rec.get("seller_kind") == "franchise"
    mode = authorization_mode(src)
    if mode == "api":
        return flagged
    if mode == "both":
        return flagged and listed
    return listed


def acceptable(rec: dict, part: mpnmod.Part, src: registry.Source | None,
               cfg: dict | None = None) -> tuple[bool, str]:
    """→ (годится ли предложение, причина отказа)."""
    cfg = cfg or config()
    quality = rec.get("match_quality")
    if quality not in accept_set(cfg):
        return False, f"артикул: {quality}"
    if not rec.get("manufacturer"):
        if quality != "exact":
            return False, "производитель площадкой не указан, а артикул не точный"
    elif rec.get("manufacturer_match") != "yes":
        return False, f"производитель {rec.get('manufacturer')!r} ≠ {part.manufacturer!r}"
    if not seller_allowed(rec, src, cfg):
        return False, f"продавец {rec.get('seller')!r} не авторизован"
    if not rec.get("price_breaks"):
        return False, "нет цены"
    return True, ""


def enrich(rec: dict, part: mpnmod.Part, rates: fxmod.Rates) -> dict | None:
    """Количество закупки, цена при нём в USD, стоимость закупки, наличие, срок.
    None — цену не посчитать."""
    breaks = [b for b in rec.get("price_breaks") or []
              if b.get("price") is not None and offermod.to_int(b.get("qty"), 0) > 0]
    if not breaks:
        return None
    qty = part.qty or 1
    # Реальный минимум заказа: наибольшее из MOQ площадки, кратности заказа
    # (Mult у Mouser, multiples у TME, packSize у Farnell; у DigiKey кратности нет)
    # и нижнего ценового брекета. Меньше этого площадка не продаст.
    moq = int(rec.get("moq") or 1)
    multiple = int(rec.get("order_multiple") or 0)
    lowest = min(offermod.to_int(b["qty"]) for b in breaks)
    min_order = max(moq, multiple, lowest)
    order_qty = max(qty, min_order)
    if multiple > 1:
        order_qty = math.ceil(order_qty / multiple) * multiple
    price, break_qty, _below = offermod.price_at(breaks, order_qty)
    if price is None:
        return None
    usd = rates.to_usd(price, rec.get("currency") or "USD")
    if usd is None:
        return None
    stock = int(rec.get("stock_qty") or 0)
    days = rec.get("lead_time_days")
    weeks = None
    if days is not None and days > 0:
        weeks = max(1, math.ceil(int(days) / 7))
    rec["_price_native"] = price
    rec["_price_usd"] = round(usd, 6)
    rec["_break_qty"] = break_qty
    rec["_moq"] = min_order
    rec["_moq_exceeded"] = min_order > qty
    rec["_order_qty"] = order_qty
    rec["_total_usd"] = round(usd * order_qty, 4)
    rec["_stock"] = stock
    rec["_in_stock"] = stock >= order_qty > 0
    rec["_lead_weeks"] = weeks
    return rec


def preferred(rec: dict, src: registry.Source | None, cfg: dict) -> bool:
    """Площадка из preferred_sources: франшиза — по id, агрегатор — по имени продавца."""
    names = [str(n).lower() for n in cfg.get("preferred_sources") or []]
    if not names:
        return False
    if src is not None and src.kind == "franchise":
        return (rec.get("source_id") or "").lower() in names
    seller = "".join(ch for ch in (rec.get("seller") or "").lower() if ch.isalnum())
    return any(name in seller for name in names)


def _key(rec: dict):
    return (rec.get("_tier", 0 if rec["_in_stock"] else 2), rec["_total_usd"],
            rec["_price_usd"], -rec["_stock"])


def _distributor(rec: dict, src: registry.Source | None) -> str:
    return src.title if src is not None and src.kind == "franchise" else (rec.get("seller") or "")


def _brief(rec: dict, src: registry.Source | None) -> dict:
    """Краткая запись предложения для блоков «Вариант 1–3» отчёта."""
    return {
        "distributor": _distributor(rec, src), "distr_pn": rec.get("sku") or "",
        "resolved_mpn": rec.get("offer_pn") or "", "moq": rec["_moq"], "stock": rec["_stock"],
        "in_stock": rec["_in_stock"], "lead": None if rec["_in_stock"] else rec["_lead_weeks"],
        "price_usd": rec["_price_usd"], "order_qty": rec["_order_qty"],
        "total_usd": rec["_total_usd"], "source_id": rec.get("source_id"),
    }


def ranked(offers: list[dict], part: mpnmod.Part, rates: fxmod.Rates,
           sources_by_id: dict[str, registry.Source], cfg: dict | None = None
           ) -> tuple[list[dict], dict[str, int]]:
    """→ (допущенные предложения по убыванию пригодности, причины отказов)."""
    cfg = cfg or config()
    rejected: dict[str, int] = {}
    candidates: list[dict] = []
    for rec in offers:
        src = sources_by_id.get(rec.get("source_id") or "")
        ok, why = acceptable(rec, part, src, cfg)
        if not ok:
            rejected[why] = rejected.get(why, 0) + 1
            continue
        if enrich(rec, part, rates) is None:
            rejected["нет цены при количестве"] = rejected.get("нет цены при количестве", 0) + 1
            continue
        if rec["_in_stock"]:
            first = preferred(rec, src, cfg) and not rec["_moq_exceeded"]
            rec["_tier"] = 0 if first else 1
        else:
            rec["_tier"] = 2
        candidates.append(rec)
    candidates.sort(key=_key)
    return candidates, rejected


def best(offers: list[dict], part: mpnmod.Part, rates: fxmod.Rates,
         sources_by_id: dict[str, registry.Source], cfg: dict | None = None) -> dict:
    """Одно предложение по регламенту либо RFQ с причинами отказов."""
    cfg = cfg or config()
    candidates, rejected = ranked(offers, part, rates, sources_by_id, cfg)
    if not candidates:
        reason = "; ".join(f"{why} ×{n}" if n > 1 else why for why, n in rejected.items())
        return rfq(part, reason or "ничего не найдено")

    chosen = candidates[0]
    src = sources_by_id.get(chosen.get("source_id") or "")
    alternatives: list[dict] = []
    seen: set[str] = set()
    for rec in candidates:
        brief = _brief(rec, sources_by_id.get(rec.get("source_id") or ""))
        name = brief["distributor"].lower()
        if name in seen:
            continue
        seen.add(name)
        alternatives.append(brief)
        if len(alternatives) >= int(cfg.get("alternatives", 3)):
            break
    return {
        "status": "FOUND",
        "pn": part.mpn, "qty": part.qty, "manufacturer": chosen.get("manufacturer") or part.manufacturer,
        "description": part.raw,
        "distributor": _distributor(chosen, src), "distr_pn": chosen.get("sku") or "",
        "resolved_mpn": chosen.get("offer_pn") or "",
        "quality": chosen.get("match_quality"),
        "moq": chosen["_moq"], "stock": chosen["_stock"],
        "in_stock": chosen["_in_stock"],
        "lead": None if chosen["_in_stock"] else chosen["_lead_weeks"],
        "price_usd": chosen["_price_usd"], "price_native": chosen["_price_native"],
        "currency": chosen.get("currency") or "USD",
        "min_not_met": chosen["_moq_exceeded"], "break_qty": chosen["_break_qty"],
        "order_qty": chosen["_order_qty"], "total_usd": chosen["_total_usd"],
        "source_id": chosen.get("source_id"), "source_url": chosen.get("source_url") or "",
        "candidates": len(candidates), "alternatives": alternatives,
        "llm_assisted": False, "llm_reason": "",
    }


WAREHOUSE_ID = "warehouse"


def decide(offers: list[dict], part: mpnmod.Part, stock: dict | None, rates: fxmod.Rates,
           sources_by_id: dict[str, registry.Source], cfg: dict | None = None,
           label: str = "Склад") -> dict:
    """Склад против API. Сценарий A — всё через API; B — сколько есть со склада плюс
    остаток через API. Сначала наличие, затем меньшая стоимость. Склад всегда
    попадает в результат (поля stock_*), даже если проиграл."""
    cfg = cfg or config()
    full = best(offers, part, rates, sources_by_id, cfg)
    full["from_stock"], full["to_buy"] = 0, part.qty
    if not stock or int(stock.get("avail") or 0) <= 0 or part.qty <= 0:
        return full

    price_rub = stock.get("price_rub")
    price_usd = round(price_rub / rates.usd_rub, 6) if price_rub and rates.usd_rub else None
    info = {
        "stock_avail": int(stock["avail"]), "stock_dc": stock.get("dc") or "",
        "stock_pn": stock.get("pn") or "", "stock_price_rub": price_rub,
        "stock_price_usd": price_usd,
    }
    take = min(info["stock_avail"], part.qty)
    rest = part.qty - take
    rest_res = None
    if rest > 0:
        rest_res = best(offers, dataclasses.replace(part, qty=rest), rates, sources_by_id, cfg)

    use_stock = True
    if price_usd is not None and full["status"] == "FOUND":
        if rest_res is not None and rest_res["status"] != "FOUND":
            use_stock = False             # остаток через API не закрыть, а вся позиция закрывается
        else:
            b_in_stock = rest_res is None or rest_res["in_stock"]
            b_cost = take * price_usd + (rest_res["total_usd"] if rest_res else 0.0)
            use_stock = (0 if b_in_stock else 1, b_cost) <= (0 if full["in_stock"] else 1,
                                                              full["total_usd"])
    if not use_stock:
        full.update(info)
        return full

    if rest_res is None:                  # склад закрывает позицию целиком
        result = {
            "status": "FOUND", "pn": part.mpn, "qty": part.qty,
            "manufacturer": stock.get("manufacturer") or part.manufacturer,
            "description": part.raw, "distributor": label, "distr_pn": "",
            "resolved_mpn": stock.get("pn") or "", "quality": stock.get("quality"),
            "moq": 1, "stock": info["stock_avail"], "in_stock": True, "lead": None,
            "price_usd": price_usd, "price_rub": price_rub, "price_native": price_rub,
            "currency": "RUB", "min_not_met": False, "break_qty": 1,
            "order_qty": take, "total_usd": round(take * price_usd, 4) if price_usd else None,
            "source_id": WAREHOUSE_ID, "source_url": "", "candidates": full.get("candidates", 0),
            "alternatives": full.get("alternatives") or [],     # для сравнения, на полное количество
            "llm_assisted": False, "llm_reason": "",
        }
    else:                                 # со склада сколько есть, остаток — API (или RFQ)
        result = rest_res
        result["qty"] = part.qty          # в колонке C остаётся количество из запроса
        if result["status"] != "FOUND":
            result["manufacturer"] = stock.get("manufacturer") or part.manufacturer
    result.update(info)
    result["from_stock"], result["to_buy"] = take, rest
    return result


def rfq(part: mpnmod.Part, reason: str = "") -> dict:
    return {
        "status": "RFQ", "pn": part.mpn, "qty": part.qty, "manufacturer": part.manufacturer,
        "description": part.raw, "reason": reason, "llm_assisted": False,
    }
