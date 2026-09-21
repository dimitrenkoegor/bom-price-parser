"""Собственный склад: xlsx-выгрузка остатков как ещё один источник цены.

Лист и шапка ищутся по названиям колонок («P/N для МП», «Производитель»,
«Доступное кол-во», «Цена руб. с НДС», «DC»). Сопоставление с позицией BOM — тот же
регламент, что для площадок: mpn.match_quality(strict=True) из accept_quality и
совпавший производитель. Цена хранится как есть — рубли с НДС; пересчёт в USD и
сравнение с дистрибьюторами живут в select.decide().
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path

from . import mpn as mpnmod
from . import offer as offermod

# ключ поля → подстроки заголовка (без регистра); порядок важен: «доступное» раньше «кол-во»
_HEADER_KEYS = (
    ("pn", ("p/n для мп",)),
    ("pn_old", ("p/n (старое)", "p/n старое")),
    ("manufacturer", ("производитель",)),
    ("avail", ("доступное",)),
    ("reserve", ("бронь",)),
    ("qty", ("кол-во", "количество")),
    ("dc", ("dc",)),
    ("price_rub", ("цена",)),
    ("name", ("наименование",)),
)


@dataclass
class Row:
    pns: list[str]
    manufacturer: str
    avail: int
    price_rub: float | None
    dc: str
    name: str = ""


@dataclass
class Warehouse:
    path: Path
    sheet: str
    rows: list[Row] = field(default_factory=list)
    _cache: dict = field(default_factory=dict)

    def lookup(self, part: mpnmod.Part, accept: set[str]) -> dict | None:
        """Складской остаток под позицию либо None. Строки одного артикула суммируются,
        цена — средневзвешенная по доступному количеству."""
        if not part.mpn or not part.manufacturer:
            return None
        key = (mpnmod.canonical(part.mpn), part.manufacturer.lower())
        if key in self._cache:
            return self._cache[key]
        rank = {q: i for i, q in enumerate(mpnmod.QUALITIES)}
        hits: list[tuple[int, str, Row]] = []
        for row in self.rows:
            best_pn, best_q = "", ""
            for pn in row.pns:
                quality, _delta = mpnmod.match_quality(part.mpn, pn, strict=True)
                if quality in accept and (not best_q or rank[quality] < rank[best_q]):
                    best_pn, best_q = pn, quality
            if not best_q:
                continue
            if row.manufacturer:
                if mpnmod.manufacturer_match(part.manufacturer, row.manufacturer) != "yes":
                    continue
            elif best_q != "exact":
                continue                  # без производителя принимаем только точный артикул
            hits.append((rank[best_q], best_pn, row))
        result = None
        if hits:
            hits.sort(key=lambda h: h[0])
            avail = sum(h[2].avail for h in hits)
            priced = [(h[2].avail, h[2].price_rub) for h in hits if h[2].price_rub]
            price = None
            if priced:
                price = round(sum(a * p for a, p in priced) / sum(a for a, _ in priced), 2)
            dcs = []
            for _r, _pn, row in hits:
                if row.dc and row.dc not in dcs:
                    dcs.append(row.dc)
            result = {
                "pn": hits[0][1], "quality": mpnmod.QUALITIES[hits[0][0]],
                "manufacturer": hits[0][2].manufacturer, "avail": avail,
                "price_rub": price, "dc": ", ".join(dcs), "rows": len(hits),
            }
        self._cache[key] = result
        return result


def _find_header(ws, scan_rows: int = 10) -> tuple[int, dict]:
    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=scan_rows, values_only=True), 1):
        cols: dict[str, int] = {}
        for col, value in enumerate(row):
            text = str(value or "").strip().lower()
            if not text:
                continue
            for name, needles in _HEADER_KEYS:
                if name not in cols and any(n in text for n in needles):
                    cols[name] = col
                    break
        if "pn" in cols and ("avail" in cols or "qty" in cols):
            return idx, cols
    return 0, {}


def _dc_text(value) -> str:
    if value is None or value == "" or value == 0:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def load(path: Path, sheet: str = "") -> Warehouse:
    """Читает выгрузку склада. FileNotFoundError — файла нет; ValueError — нет шапки."""
    import openpyxl

    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        names = [sheet] if sheet else wb.sheetnames
        for name in names:
            if name not in wb.sheetnames:
                raise ValueError(f"в файле склада нет листа {name!r}")
            ws = wb[name]
            header_row, cols = _find_header(ws)
            if header_row:
                break
        else:
            raise ValueError("в файле склада не найдена шапка: нужны колонки «P/N для МП» "
                             "и «Доступное кол-во» (или «Кол-во»)")
        out = Warehouse(path=path, sheet=ws.title)

        def cell(row, key):
            idx = cols.get(key)
            return row[idx] if idx is not None and idx < len(row) else None

        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            pns = []
            # «P/N (СТАРОЕ)» перечисляет написания через « / »; косая без пробелов —
            # часть артикула (VL-1220/HFN, 23_TNC-50-0-2/133_NE)
            olds = re.split(r"\s+/\s*|\s*/\s+", str(cell(row, "pn_old") or ""))
            for raw in (cell(row, "pn"), *olds):
                text = str(raw or "").strip()
                if len(mpnmod.canonical(text)) >= 3 and text not in pns:
                    pns.append(text)
            if not pns:
                continue
            avail_raw = cell(row, "avail")
            if isinstance(avail_raw, (int, float)) and not isinstance(avail_raw, bool):
                avail = int(avail_raw)
            else:
                avail = offermod.to_int(cell(row, "qty"), 0) - offermod.to_int(cell(row, "reserve"), 0)
            if avail <= 0:
                continue
            price = offermod.to_float(cell(row, "price_rub"))
            out.rows.append(Row(
                pns=pns, manufacturer=str(cell(row, "manufacturer") or "").strip(),
                avail=avail, price_rub=round(price, 2) if price and price > 0 else None,
                dc=_dc_text(cell(row, "dc")), name=str(cell(row, "name") or "").strip()))
        return out
    finally:
        wb.close()
