"""Опрос API по одной позиции: источники × варианты написания → предложения в памяти.

Журналов нет — котировщику нужен ответ здесь и сейчас. Зато есть кэш сырых
ответов (work/cache, TTL из settings) и суточные квоты: повторный прогон того же
запроса в сеть не ходит, а oemsecrets не тратит дневной лимит впустую.

Второй проход: если предложения нашлись по написанию, отличному от запрошенного
(суффикс, маска, префикс серии), точный найденный артикул задаётся всем
источникам ещё раз — точечный поиск у Mouser/TME/Farnell даёт больше, чем keyword.
"""

from __future__ import annotations

from dataclasses import dataclass, field

from . import adapters, mpn as mpnmod, offer as offermod, registry, store
from . import select as selectmod

_QUALITY_RANK = {q: i for i, q in enumerate(mpnmod.QUALITIES)}


@dataclass
class Stats:
    queries: int = 0
    cached: int = 0
    errors: int = 0
    by_source: dict = field(default_factory=dict)

    def bump(self, source_id: str, key: str, n: int = 1, text: str = "") -> None:
        row = self.by_source.setdefault(
            source_id, {"queries": 0, "cached": 0, "offers": 0, "errors": 0, "error_text": ""})
        row[key] = row.get(key, 0) + n
        if text:
            row["error_text"] = text[:160]


ROLES = ("only", "first", "main", "fallback", "off")
LEAD_ROLES = ("only", "first")


def source_settings(source_id: str) -> dict:
    """Настройка площадки: умолчания store.SOURCE_DEFAULTS + секция [<id>] settings.toml."""
    return store.source_settings(source_id)


def role(src: registry.Source) -> str:
    """only — опрашивается первой, франшизные API выключены, пока она отвечает
    (включаются по позиции, только если она упала: нет ключа, квота, ошибка);
    first — первой, франшизные API спрашиваются только по продавцам, которых у неё
    не нашлось; main — основной проход наравне с франшизными;
    fallback — добивка RFQ-остатка; off — не опрашивать.
    Без mode: франшизные — main, агрегаторы — fallback (oemsecrets — only из умолчаний)."""
    mode = str(source_settings(src.id).get("mode") or "").strip().lower()
    if mode in ROLES:
        return mode
    if mode:
        raise SystemExit(f"[{src.id}] mode = {mode!r}: допустимо {', '.join(ROLES)}")
    return "main" if src.kind == "franchise" else "fallback"


def sources_for(*stages: str) -> list[registry.Source]:
    """Готовые площадки этапов: only | first | main | fallback."""
    return [s for s in usable_sources(("franchise", "aggregator")) if role(s) in stages]


def _seller_filter(src: registry.Source, raws: list[dict]) -> list[dict]:
    """Фильтры продавцов из [<id>]: regions, exclude_sellers, only_sellers, in_stock_only.
    Работают по сырым предложениям после кэша — правка настроек действует сразу."""
    cfg = source_settings(src.id)
    regions = {r.strip().lower() for r in cfg.get("regions") or [] if r.strip()}
    exclude = [s.strip().lower() for s in cfg.get("exclude_sellers") or [] if s.strip()]
    only = [s.strip().lower() for s in cfg.get("only_sellers") or [] if s.strip()]
    in_stock_only = bool(cfg.get("in_stock_only"))
    if not (regions or exclude or only or in_stock_only):
        return raws
    out = []
    for raw in raws:
        seller = (raw.get("seller") or "").lower()
        if regions and (raw.get("ship_from") or "").strip().lower() not in regions:
            continue
        if exclude and any(name in seller for name in exclude):
            continue
        if only and not any(name in seller for name in only):
            continue
        if in_stock_only and offermod.to_int(raw.get("stock_qty"), 0) <= 0:
            continue
        out.append(raw)
    return out


def usable_sources(kinds: tuple[str, ...] = ("franchise",)) -> list[registry.Source]:
    """Площадки тира api, включённые, с ключами и достижимые. kinds — franchise | aggregator."""
    out = []
    for src in registry.load_sources():
        if src.tier != "api" or not src.enabled or src.kind not in kinds:
            continue
        if src.missing_keys() or not src.reachable or role(src) == "off":
            continue
        limit = store.env("OEMSECRETS_DAILY_LIMIT") if src.id == "oemsecrets" else ""
        if limit and limit.isdigit():
            src.rate = dict(src.rate, daily=int(limit))
        out.append(src)
    return out


def _variants_for(part: mpnmod.Part, src: registry.Source) -> list[dict]:
    variants = part.variants or mpnmod.build_variants(part.mpn)
    if part.mpn_script == "cyrillic" and not src.accepts_cyrillic_mpn:
        variants = [v for v in variants if not mpnmod.has_cyrillic(v["mpn"])]
    return variants


def _best_symbol(requested: str, raw: dict) -> tuple[str, str, str]:
    """У площадки может быть несколько написаний артикула (TME): берём лучшее совпадение."""
    candidates = [raw.get("offer_mpn") or raw.get("offer_pn") or ""] + list(raw.get("alt_mpns") or [])
    best = ("", "mismatch", "")
    for cand in candidates:
        cand = (cand or "").strip()
        if not cand:
            continue
        quality, delta = mpnmod.match_quality(requested, cand, strict=True)
        if _QUALITY_RANK[quality] < _QUALITY_RANK[best[1]] or not best[0]:
            best = (cand, quality, delta)
    return best


def _finalize(raw: dict, part: mpnmod.Part, src: registry.Source, variant_id: str,
              raw_ref: str) -> dict | None:
    offer_pn, quality, delta = _best_symbol(part.mpn, raw)
    if quality == "mismatch":
        return None
    currency = raw.get("currency") or src.currency or "USD"
    lead_days = raw.get("lead_time_days")
    if lead_days is None:
        lead_days = offermod.lead_days(raw.get("lead_time_raw"))
    return offermod.new(
        run_id="", fetched_at=store.utcnow(),
        part_id=part.part_id, req_pn=part.mpn, req_qty=part.qty,
        req_manufacturer=part.manufacturer,
        source_id=src.id, source_title=src.title,
        source_url=raw.get("source_url") or src.deep_link(part.mpn),
        seller=raw.get("seller") or src.title,
        seller_kind=raw.get("seller_kind") or src.kind,
        offer_pn=offer_pn, offer_mpn=offer_pn, sku=raw.get("sku") or "",
        manufacturer=raw.get("manufacturer") or "",
        manufacturer_match=mpnmod.manufacturer_match(part.manufacturer, raw.get("manufacturer") or ""),
        match_quality=quality, match_delta=delta, variant=variant_id,
        stock_qty=raw.get("stock_qty"), stock_note=raw.get("stock_note") or "",
        moq=raw.get("moq"), order_multiple=raw.get("order_multiple"),
        packaging=raw.get("packaging") or "",
        lead_time_days=lead_days, lead_time_raw=str(raw.get("lead_time_raw") or ""),
        ship_from=raw.get("ship_from") or "",
        date_code=raw.get("date_code") or "",
        date_code_source=offermod.dc_source(src, raw.get("date_code") or ""),
        price_breaks=offermod.clean_breaks(raw.get("price_breaks"), currency),
        currency=currency, lifecycle=raw.get("lifecycle") or "", rohs=raw.get("rohs") or "",
        provenance="api", raw_ref=raw_ref,
    )


def query(src: registry.Source, text: str, part: mpnmod.Part, variant_id: str,
          stats: Stats, use_cache: bool = True) -> list[dict]:
    """Один запрос к площадке. Исключения наружу — их считает вызывающий."""
    ttl = float(store.settings().get("cache", {}).get("price_ttl_hours", 24))
    raws = store.cache_get(src.id, text, ttl) if use_cache else None
    if raws is not None:
        stats.cached += 1
        stats.bump(src.id, "cached")
    else:
        if src.daily_limit and not store.quota_take(src.id, src.daily_limit):
            raise RuntimeError(f"суточная квота исчерпана ({src.daily_limit}/сут) — остаток завтра")
        raws, _payload = adapters.get(src.adapter)(src, text)
        store.cache_put(src.id, text, raws)
        stats.queries += 1
        stats.bump(src.id, "queries")
    out = []
    for raw in _seller_filter(src, raws or []):
        rec = _finalize(raw, part, src, variant_id, store.cache_path(src.id, text).name)
        if rec:
            out.append(rec)
    stats.bump(src.id, "offers", len(out))
    return out


def collect_part(part: mpnmod.Part, sources: list[registry.Source], stats: Stats,
                 use_cache: bool = True, log=print) -> list[dict]:
    """Все предложения площадок по позиции. По каждой площадке варианты написания
    перебираются до первого, давшего хоть что-то."""
    offers: list[dict] = []
    for src in sources:
        offers.extend(_collect_one(part, src, stats, use_cache, log)[0])
    return offers


def _collect_one(part: mpnmod.Part, src: registry.Source, stats: Stats, use_cache: bool,
                 log) -> tuple[list[dict], bool]:
    """Одна площадка, варианты до первого попадания → (предложения, ответила ли без ошибки)."""
    for variant in _variants_for(part, src):
        try:
            got = query(src, variant["mpn"], part, variant["id"], stats, use_cache)
        except Exception as exc:                      # noqa: BLE001 — площадка не роняет прогон
            stats.errors += 1
            stats.bump(src.id, "errors", text=f"{type(exc).__name__}: {exc}")
            log(f"    {src.id}: {type(exc).__name__}: {str(exc)[:120]}")
            return [], False
        if got:
            return got, True
    return [], True


def resolved_mpns(offers: list[dict], part: mpnmod.Part, accept: set[str],
                  limit: int = 3) -> list[str]:
    """Точные артикулы из принятых предложений, отличные от запрошенного написания."""
    seen: set[str] = set()
    out: list[str] = []
    requested = mpnmod.canonical(part.mpn)
    for rec in offers:
        if rec.get("match_quality") not in accept:
            continue
        pn = (rec.get("offer_pn") or "").strip()
        key = mpnmod.canonical(pn)
        if not pn or key == requested or key in seen:
            continue
        seen.add(key)
        out.append(pn)
        if len(out) >= limit:
            break
    return out


def collect_with_resolution(part: mpnmod.Part, sources: list[registry.Source], stats: Stats,
                            accept: set[str], use_cache: bool = True, log=print) -> list[dict]:
    """Основной проход + повторный опрос найденными точными артикулами."""
    offers = collect_part(part, sources, stats, use_cache, log)
    return _resolve(part, offers, sources, stats, accept, use_cache)


def covered_sources(offers: list[dict], part: mpnmod.Part, lead: registry.Source,
                    others: list[registry.Source]) -> list[str]:
    """id франшизных площадок, чей продавец уже дал у lead годное предложение
    (артикул, производитель, авторизация, цена) — их API по позиции не спрашиваем."""
    covers = source_settings(lead.id).get("covers") or {}
    cfg = selectmod.config()
    good = {(rec.get("seller") or "").strip().lower() for rec in offers
            if selectmod.acceptable(rec, part, lead, cfg)[0]}
    out = []
    for src in others:
        names = {n.strip().lower() for n in covers.get(src.id) or []}
        if names & good:
            out.append(src.id)
    return out


def collect_lead_first(part: mpnmod.Part, lead: registry.Source, others: list[registry.Source],
                       stats: Stats, accept: set[str], use_cache: bool = True,
                       log=print) -> list[dict]:
    """Сначала lead (oemsecrets). Он упал (нет ключа, квота, ошибка) — позиция идёт через
    все франшизные API, как без него. Ответил:
      only  — франшизные API не спрашиваются вовсе (их продавцы уже есть в lead);
      first — спрашиваются только те, чьего продавца у lead не нашлось.
    Второй проход точными артикулами — только франшизным: lead ищет по подстроке
    и написания-соседи у него уже есть."""
    first, ok = _collect_one(part, lead, stats, use_cache, log)
    if not ok:
        if others:
            log(f"    {lead.id} не ответил — позиция через прямые API")
        return collect_with_resolution(part, others, stats, accept, use_cache, log)
    if role(lead) == "only":
        return first
    covered = covered_sources(first, part, lead, others)
    if covered:
        log(f"    {lead.id}: уже есть {', '.join(covered)} — их API не спрашиваем")
    rest = [s for s in others if s.id not in covered]
    offers = first + collect_part(part, rest, stats, use_cache, log)
    return _resolve(part, offers, rest, stats, accept, use_cache)


def _resolve(part: mpnmod.Part, offers: list[dict], sources: list[registry.Source], stats: Stats,
             accept: set[str], use_cache: bool) -> list[dict]:
    """Повторный опрос sources найденными точными артикулами + слияние без дублей."""
    limit = int(store.settings().get("selection", {}).get("resolved_limit", 3))
    extra: list[dict] = []
    for rmpn in resolved_mpns(offers, part, accept, limit):
        for src in sources:
            try:
                extra.extend(query(src, rmpn, part, "resolved", stats, use_cache))
            except Exception as exc:                  # noqa: BLE001
                stats.errors += 1
                stats.bump(src.id, "errors", text=f"{type(exc).__name__}: {exc}")
    seen: set[tuple] = set()
    merged: list[dict] = []
    for rec in offers + extra:
        key = (rec.get("source_id"), rec.get("seller"), rec.get("sku") or "",
               mpnmod.canonical(rec.get("offer_pn") or ""))
        if key in seen:
            continue
        seen.add(key)
        merged.append(rec)
    return merged


def summary(stats: Stats) -> str:
    lines = [f"Запросов: {stats.queries}, из кэша: {stats.cached}, ошибок: {stats.errors}"]
    for source_id, row in sorted(stats.by_source.items()):
        note = f"  {row['error_text']}" if row.get("error_text") else ""
        lines.append(f"  {source_id:<12} запросов {row['queries']:>4}  из кэша {row['cached']:>4}  "
                     f"предложений {row['offers']:>5}  ошибок {row['errors']:>3}{note}")
    return "\n".join(lines)
