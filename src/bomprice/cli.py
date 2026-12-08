"""CLI котировщика. Флаги совместимы с прежним price_parser.py — их вызывают
bat-файлы и mail_monitor.py (--input --output --preview-path --yes).

Поток:
  1. позиции из Excel/txt (или одна из --once) → превью → пауза без --yes;
  2. курс ЦБ; готовность площадок по .env;
  3. собственный склад (warehouse) → по каждой позиции: oemsecrets (mode = "only",
     умолчание) — франшизные API только если он не ответил; при "first" — по продавцам,
     которых у него не нашлось; при "main" — все наравне → регламент отбора
     (select.decide: склад против API, приоритет DigiKey/Mouser);
  4. RFQ-остаток: агрегаторы с mode = "fallback" (в пределах квоты), затем LLM-контур;
  5. xlsx по эталону + две строки итога для монитора.
"""

from __future__ import annotations

import argparse
import concurrent.futures
import re
import sys
from pathlib import Path

from . import bomread, collect as collectmod, fx as fxmod, llm, registry, report, select as selectmod, store
from . import warehouse as whmod


def _col(text: str) -> int:
    text = (text or "").strip().upper()
    if not text or text == "0":
        return 0
    if text.isdigit():
        return int(text)
    if re.fullmatch(r"[A-Z]{1,3}", text):
        num = 0
        for ch in text:
            num = num * 26 + (ord(ch) - ord("A") + 1)
        return num
    raise argparse.ArgumentTypeError(f"колонка задаётся буквой (B) или числом (2), не {text!r}")


def load_items(args, log=print) -> list:
    if args.once:
        return [bomread.literal_part(1, args.once[0], int(args.once[1]), args.manufacturer or "")]
    if args.input:
        path = Path(args.input)
        if not path.is_absolute():
            path = store.ROOT / path
    else:
        path = bomread.autopick_request()
        if path is None:
            txt = store.ROOT / "input.txt"
            if txt.exists():
                log(f"Excel-запрос не найден, читаю {txt.name}")
                return bomread.read_txt(txt)
            raise SystemExit("Не найден ни Excel-запрос, ни input.txt. Положите файл запроса в start/.")
        log(f"Авто-выбран запрос: {path.name}")
    if not path.exists():
        raise SystemExit(f"Файл не найден: {path}")
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return bomread.read_bom(path, sheet=args.sheet, header_row=args.header_row,
                                pn_col=args.pn_col, name_col=args.name_col,
                                qty_col=args.qty_col, mfr_col=args.mfr_col, log=log)
    if path.suffix.lower() == ".xls":
        raise SystemExit(f"{path.name}: формат .xls не читается — пересохраните как .xlsx")
    return bomread.read_txt(path)


def print_preview(parts, preview_path, log=print) -> None:
    log(f"\nРаспознано позиций: {len(parts)}. Превью: {preview_path}")
    for part in parts[:30]:
        flag = ""
        if not part.mpn:
            flag = "  <-- ПУСТО, впишите артикул!"
        elif not part.manufacturer:
            flag = "  <-- нет производителя: уйдёт в RFQ"
        log(f"  #{part.part_id:>3}  {part.mpn or '(нет)':<28} x{part.qty:<6} {part.manufacturer}{flag}")
    if len(parts) > 30:
        log(f"  ... ещё {len(parts) - 30}")


def load_warehouse(args, log=print):
    """Склад из [warehouse] настроек или --warehouse. Нет файла — работаем только по API."""
    cfg = store.settings().get("warehouse", {})
    if args.no_warehouse or not (args.warehouse or cfg.get("enabled")):
        return None, cfg
    path = Path(args.warehouse or cfg.get("path") or "stock/NEW_Склад.xlsx")
    if not path.is_absolute():
        path = store.ROOT / path
    try:
        wh = whmod.load(path, cfg.get("sheet") or "")
    except FileNotFoundError:
        log(f"\nВНИМАНИЕ: файл склада не найден ({path}) — считаю только по API.")
        return None, cfg
    except Exception as exc:                          # noqa: BLE001 — склад не роняет прогон
        log(f"\nВНИМАНИЕ: склад не прочитан ({type(exc).__name__}: {exc}) — считаю только по API.")
        return None, cfg
    log(f"Склад: {path.name}, лист «{wh.sheet}», позиций с остатком: {len(wh.rows)}")
    return wh, cfg


def result_line(result: dict) -> str:
    """Строка консоли по позиции: склад, докупка, выбранный дистрибьютор."""
    head = ""
    if result.get("stock_avail"):
        price = result.get("stock_price_rub")
        head = (f"склад {result['stock_avail']} шт"
                + (f" × {price:.2f} ₽" if price else " без цены")
                + f", взять {result.get('from_stock', 0)}, докупить {result.get('to_buy', 0)}  ")
    if result["status"] != "FOUND":
        return f"    -> {head}RFQ ({result.get('reason', '')[:100]})"
    if result.get("source_id") == selectmod.WAREHOUSE_ID:
        return f"    -> {head}всё со склада"
    tag = "В наличии" if result["in_stock"] else "под заказ"
    return (f"    -> {head}{result['distributor']}  ${result['price_usd']:.3f}  "
            f"({tag}, склад {result['stock']}, MOQ {result['moq']}, "
            f"закупка {result['order_qty']} шт = ${result['total_usd']:.2f})")


def run(args, log=print) -> int:
    preview_path = Path(args.preview_path) if args.preview_path else store.PREVIEW

    # 1) позиции
    if args.from_preview and preview_path.exists():
        parts = bomread.read_preview(preview_path)
        log(f"Читаю из превью: {preview_path.name}")
    else:
        parts = load_items(args, log)
    if args.limit:
        parts = parts[: args.limit]

    # 2) превью + чекпоинт
    if not args.once and not args.from_preview:
        bomread.write_preview(parts, preview_path)
        print_preview(parts, preview_path, log)
        if args.preview_only:
            log("\nРежим превью: файл сохранён, цены не искались.")
            return 0
        if not args.yes:
            log(f"\nПроверьте/поправьте {preview_path.name} в Excel и СОХРАНИТЕ его.")
            answer = input("Нажмите Enter для поиска цен, или N для выхода: ").strip().lower()
            if answer == "n":
                log("Остановлено. Поправьте превью и запустите снова.")
                return 0
            if preview_path.exists():
                parts = bomread.read_preview(preview_path)

    # 3) курс и площадки
    rates = fxmod.load(rub_rate=args.rub_rate or 0.0, markup=args.rub_markup)
    log(f"USD/RUB: {rates.usd_rub:.4f} ({rates.source}, {rates.at})")
    # этап площадки — mode в её настройке (oemsecrets по умолчанию first, см. store.SOURCE_DEFAULTS)
    first_sources = collectmod.sources_for(*collectmod.LEAD_ROLES)
    lead = first_sources[0] if first_sources else None
    lead_only = lead is not None and collectmod.role(lead) == "only"
    main_sources = first_sources[1:] + collectmod.sources_for("main")
    fallback_sources = collectmod.sources_for("fallback")
    queried = ([lead] if lead else []) + main_sources
    all_sources = registry.load_sources()
    sources_by_id = {s.id: s for s in all_sources}
    if not queried:
        log("\nВНИМАНИЕ: ни одна площадка не готова (нет ключей в .env?). Все позиции уйдут в RFQ.")
        for src in all_sources:
            state, why = registry.readiness(src)
            log(f"  {src.id:<12} {state} {why}")
    else:
        log(f"\nАктивные источники: "
            + (f"{lead.title}; прямые API только если он не ответит — " if lead_only
               else f"сначала {lead.title}, затем по недостающим продавцам — " if lead else "")
            + ", ".join(s.title for s in main_sources)
            + (f"; добивка RFQ: {', '.join(s.title for s in fallback_sources)}" if fallback_sources else ""))

    # 4) склад, затем поиск
    accept = selectmod.accept_set()
    wh, wh_cfg = load_warehouse(args, log)
    wh_label = wh_cfg.get("label") or "Склад"
    stocks: dict[int, dict | None] = {}
    stats = collectmod.Stats()
    use_cache = not args.no_cache
    results: list[dict] = [None] * len(parts)  # type: ignore[list-item]
    log(f"Позиций к поиску: {len(parts)}")

    def work(index: int) -> tuple[int, dict, list[str]]:
        part = parts[index]
        lines = [f"[{index + 1}/{len(parts)}] #{part.part_id}: {part.mpn or '(нет артикула)'}  qty={part.qty}"]
        if not part.mpn:
            return index, selectmod.rfq(part, "артикул не распознан"), lines + ["    -> RFQ: артикул не распознан"]
        if not part.manufacturer:
            return index, selectmod.rfq(part, "производитель не указан"), lines + ["    -> RFQ: производитель не указан"]
        stocks[index] = wh.lookup(part, accept) if wh is not None else None
        if lead:
            offers = collectmod.collect_lead_first(part, lead, main_sources, stats, accept,
                                                   use_cache, log=lines.append)
        else:
            offers = collectmod.collect_with_resolution(part, main_sources, stats, accept, use_cache,
                                                        log=lines.append)
        result = selectmod.decide(offers, part, stocks[index], rates, sources_by_id, label=wh_label)
        lines.append(result_line(result))
        return index, result, lines

    workers = max(1, int(store.settings().get("run", {}).get("workers", 4)))
    with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as pool:
        for index, result, lines in pool.map(work, range(len(parts))):
            results[index] = result
            log("\n".join(lines))

    # 5) добивка RFQ: агрегаторы в пределах квоты, позиции с бо́льшим количеством первыми
    if fallback_sources:
        pending = sorted([i for i, r in enumerate(results) if r["status"] == "RFQ"
                          and parts[i].mpn and parts[i].manufacturer],
                         key=lambda i: -parts[i].qty)
        recovered = 0
        for i in pending:
            offers = collectmod.collect_part(parts[i], fallback_sources, stats, use_cache, log)
            cand = selectmod.decide(offers, parts[i], stocks.get(i), rates, sources_by_id,
                                    label=wh_label)
            if cand["status"] == "FOUND":
                results[i] = cand
                recovered += 1
                log(f"    {cand['source_id']}: {parts[i].mpn} -> {cand['distributor']} ${cand['price_usd']}")
        if recovered:
            log(f"Добивка через агрегаторы: найдено ещё {recovered}")

    # 6) LLM-контур
    try:
        llm.assisted_pass(results, parts, [lead] if lead_only else queried, sources_by_id, rates,
                          stats, use_cache, log, stocks=stocks, stock_label=wh_label)
    except Exception as exc:                          # noqa: BLE001
        log(f"LLM-контур пропущен: {exc}")

    log("\n" + collectmod.summary(stats))
    out_path = Path(args.output) if args.output else store.DEFAULT_OUTPUT
    # в сноску — площадки, которые реально дали ответ (в режиме only обычно один oemsecrets)
    used = [s.title for s in queried
            if stats.by_source.get(s.id, {}).get("queries", 0) + stats.by_source.get(s.id, {}).get("cached", 0)]
    report.write_results(results, out_path, rates, used or [s.title for s in queried] or ["—"], log)
    return 0


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(
        prog="price_parser.py",
        description="Цены на ЭКБ по BOM через API дистрибьюторов (DigiKey, Mouser, TME, Newark/Farnell; "
                    "oemsecrets для RFQ-остатка)")
    ap.add_argument("--input", "-i", default=None, help="Excel/txt запрос. По умолч. авто-выбор из start/")
    ap.add_argument("--output", "-o", default=None, help="итоговый xlsx (по умолч. final/BOM_Приложение_1.xlsx)")
    ap.add_argument("--sheet", default=None, help="имя листа Excel; нет — первый")
    ap.add_argument("--header-row", type=int, default=0, help="строка шапки, если не нашлась сама")
    ap.add_argument("--pn-col", type=_col, default=0, help="колонка артикула: B или 2")
    ap.add_argument("--name-col", type=_col, default=0, help="колонка наименования")
    ap.add_argument("--qty-col", type=_col, default=0, help="колонка количества")
    ap.add_argument("--mfr-col", type=_col, default=0, help="колонка производителя")
    ap.add_argument("--once", nargs=2, metavar=("PN", "QTY"), help="одна позиция для проверки")
    ap.add_argument("--manufacturer", default="", help="производитель для режима --once")
    ap.add_argument("--rub-rate", type=float, default=None, help="курс USD/RUB вручную (иначе ЦБ)")
    ap.add_argument("--rub-markup", type=float, default=None,
                    help="наценка к курсу USD/RUB (по умолч. из config/settings.toml, +4)")
    ap.add_argument("--preview-only", action="store_true", help="только распознать в превью, без цен")
    ap.add_argument("--from-preview", action="store_true", help="сразу читать превью_позиции.xlsx")
    ap.add_argument("--preview-path", type=Path, default=None,
                    help="путь к превью; нужен для изолированной обработки очереди")
    ap.add_argument("--yes", "-y", action="store_true", help="не спрашивать подтверждение")
    ap.add_argument("--limit", type=int, default=0, help="взять только первые N позиций")
    ap.add_argument("--no-cache", action="store_true", help="не брать ответы площадок из work/cache")
    ap.add_argument("--warehouse", default=None,
                    help="xlsx собственного склада (по умолч. [warehouse].path в config/settings.toml)")
    ap.add_argument("--no-warehouse", action="store_true", help="не смотреть склад, только API")
    args = ap.parse_args(argv)
    try:
        return run(args)
    except KeyboardInterrupt:
        print("\nПрервано.")
        return 130


if __name__ == "__main__":
    sys.exit(main())
