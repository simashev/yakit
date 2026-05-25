#!/usr/bin/env python3
"""
═══════════════════════════════════════════════════════════════════
  BAXI → Яндекс Маркет YML генератор
  Источник: https://baxi.ru/catalog.xml
  Стандарт: https://yandex.ru/support/marketplace/ru/assortment/auto/yml
═══════════════════════════════════════════════════════════════════

РЕЖИМЫ РАБОТЫ
─────────────
1) Инициализация — скачать каталог и создать Excel-шаблон:
       python baxi_to_yandex_yml.py --init

2) Генерация YML — применить цены/остатки из Excel и собрать фид:
       python baxi_to_yandex_yml.py

3) С явными путями:
       python baxi_to_yandex_yml.py -x prices.xlsx -o feed.yml

СТРУКТУРА Excel-файла (лист «Цены и остатки»)
──────────────────────────────────────────────
  id       — артикул из каталога BAXI (обязательно, не менять!)
  article  — артикул производителя (справочно, не редактировать)
  name     — название товара (справочно, не редактировать)
  price    — ваша цена продажи (редактировать)
  oldprice — зачёркнутая цена / старая цена (редактировать, можно оставить пустым)
  stock    — остаток на складе, шт. (редактировать; 0 = нет в наличии)
"""

import argparse
import sys
import requests
import pandas as pd
from datetime import datetime, timezone, timedelta
from lxml import etree
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border,
                              Side, PatternFill)
from openpyxl.utils import get_column_letter

# ── Конфигурация ───────────────────────────────────────────────
SOURCE_URL   = "https://baxi.ru/catalog.xml"
EXCEL_FILE   = "baxi_prices.xlsx"
OUTPUT_FILE  = "yandex_feed.yml"
SHEET_NAME   = "Цены и остатки"

SHOP_NAME    = "Ваш магазин"          # ← замените на название вашего магазина
SHOP_COMPANY = "ООО Ваша компания"    # ← юридическое название
SHOP_URL     = "https://your-shop.ru" # ← URL вашего магазина


# ══════════════════════════════════════════════════════════════
#  ШАГ 1 — Загрузка и разбор источника
# ══════════════════════════════════════════════════════════════

def fetch_source(url: str) -> bytes:
    """Загружает XML-каталог с сайта поставщика."""
    print(f"⬇  Загружаю каталог: {url}")
    headers = {"User-Agent": "Mozilla/5.0 (compatible; feed-generator/1.0)"}
    resp = requests.get(url, headers=headers, timeout=60)
    resp.raise_for_status()
    print(f"✅ Получено {len(resp.content):,} байт")
    return resp.content


def parse_source_xml(xml_bytes: bytes) -> dict:
    """
    Разбирает XML-каталог BAXI и возвращает словарь:
      {
        'shop':       {...},          # метаданные магазина
        'categories': {id: name},    # все категории
        'offers':     [offer_dict],  # список товаров
        'raw_root':   Element,       # исходное дерево (для возможного прохода)
      }
    """
    root = etree.fromstring(xml_bytes)

    # ── Метаданные магазина ──────────────────────────────────
    shop_el = root.find("shop")
    shop = {}
    if shop_el is not None:
        for tag in ("name", "company", "url", "platform", "version"):
            el = shop_el.find(tag)
            if el is not None and el.text:
                shop[tag] = el.text.strip()

    # ── Категории ────────────────────────────────────────────
    categories = {}
    cats_el = root.find(".//categories")
    if cats_el is not None:
        for cat in cats_el.findall("category"):
            cid  = cat.get("id", "")
            pid  = cat.get("parentId")
            name = (cat.text or "").strip()
            categories[cid] = {"name": name, "parentId": pid}

    # ── Офферы ───────────────────────────────────────────────
    offers_raw = []
    offers_el = root.find(".//offers")
    if offers_el is None:
        # Попытка найти альтернативные теги
        for tag in ("products", "items", "goods"):
            offers_el = root.find(f".//{tag}")
            if offers_el is not None:
                break

    if offers_el is not None:
        for offer in offers_el:
            o = _parse_offer(offer)
            if o:
                offers_raw.append(o)

    print(f"   Категорий: {len(categories)}, товаров: {len(offers_raw)}")
    return {
        "shop":       shop,
        "categories": categories,
        "offers":     offers_raw,
        "raw_root":   root,
    }


def _parse_offer(el: etree._Element) -> dict | None:
    """Извлекает поля из одного элемента <offer>."""
    offer_id = el.get("id") or el.get("article") or el.get("sku")
    if not offer_id:
        return None

    def txt(tag):
        e = el.find(tag)
        return e.text.strip() if e is not None and e.text else ""

    def txt_all(tag):
        return [e.text.strip() for e in el.findall(tag) if e.text]

    # Характеристики (<param name="...">value</param>)
    params = []
    for p in el.findall("param"):
        params.append({
            "name":  p.get("name", ""),
            "unit":  p.get("unit", ""),
            "value": (p.text or "").strip(),
        })

    return {
        "id":          offer_id,
        "available":   el.get("available", "true"),
        "name":        txt("name"),
        "vendor":      txt("vendor"),
        "vendorCode":  txt("vendorCode"),
        "barcode":     txt("barcode"),
        "description": txt("description"),
        "url":         txt("url"),
        "pictures":    txt_all("picture"),
        "price":       txt("price"),
        "oldprice":    txt("oldprice"),
        "currencyId":  txt("currencyId") or "RUB",
        "categoryId":  txt("categoryId"),
        "count":       txt("count"),
        "params":      params,
        # Дополнительные поля
        "weight":      txt("weight"),
        "dimensions":  txt("dimensions"),
        "warranty_days": txt("warranty_days"),
    }


# ══════════════════════════════════════════════════════════════
#  ШАГ 2 — Создание Excel-шаблона (--init)
# ══════════════════════════════════════════════════════════════

def create_excel_template(offers: list, path: str):
    """Создаёт Excel-файл с товарами для редактирования цен/остатков."""
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    BLUE    = "1F4E79"
    LBLUE   = "D6E4F0"
    GREEN   = "E2EFDA"
    YELLOW  = "FFF2CC"
    GREY    = "F2F2F2"

    h_font  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    h_fill  = PatternFill("solid", start_color=BLUE)
    r_font  = Font(name="Arial", size=10)
    e_font  = Font(name="Arial", size=10, bold=True)  # редактируемые
    center  = Alignment(horizontal="center", vertical="center")
    left    = Alignment(horizontal="left",   vertical="center")
    thin    = Side(style="thin", color="CCCCCC")
    brd     = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Заголовки: (field_name, отображаемая подсказка, ширина, цвет фона)
    # Строка 1 = field_name (техническое имя для скрипта)
    # Строка 2 = описание (для удобства пользователя)
    headers = [
        ("id",       "🔑 ID (не менять!)",              10, GREY),
        ("article",  "Артикул производителя",            22, LBLUE),
        ("name",     "Название товара",                  50, LBLUE),
        ("price",    "💰 Цена продажи (редактировать)",  18, GREEN),
        ("oldprice", "Старая цена (необяз.)",             18, YELLOW),
        ("stock",    "📦 Остаток шт. (редактировать)",   22, GREEN),
    ]

    for col, (field, hint, width, _) in enumerate(headers, 1):
        # Строка 1: техническое имя колонки (используется скриптом)
        cell = ws.cell(row=1, column=col, value=field)
        cell.font   = h_font
        cell.fill   = h_fill
        cell.alignment = center
        cell.border = brd
        ws.column_dimensions[get_column_letter(col)].width = width

        # Строка 2: человекочитаемая подсказка (светло-серый фон)
        hint_cell = ws.cell(row=2, column=col, value=hint)
        hint_cell.font = Font(name="Arial", size=9, italic=True, color="555555")
        hint_cell.fill = PatternFill("solid", start_color="F0F0F0")
        hint_cell.alignment = center
        hint_cell.border = brd

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 20
    ws.freeze_panes = "A3"

    # Данные начинаются с строки 3
    alt_fill = PatternFill("solid", start_color="EBF3FB")
    for r, o in enumerate(offers, 3):
        row_data = [
            o["id"],
            o.get("vendorCode") or o["id"],
            o["name"],
            o["price"] or "",
            o["oldprice"] or "",
            o.get("count") or "0",
        ]
        for c, val in enumerate(row_data, 1):
            cell = ws.cell(row=r, column=c, value=val)
            _, _, _, bg = headers[c - 1]
            cell.border    = brd
            cell.alignment = left
            cell.font      = (e_font if bg in (GREEN, YELLOW)
                              else r_font)
            if r % 2 == 0:
                cell.fill = alt_fill

        ws.row_dimensions[r].height = 18

    # Лист-инструкция
    ws2 = wb.create_sheet("Инструкция")
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 60

    guide = [
        ("Поле",           "Описание"),
        ("id",             "Уникальный ID товара из каталога BAXI. НЕ МЕНЯТЬ!"),
        ("article",        "Артикул производителя. Только для справки."),
        ("name",           "Название товара. Только для справки."),
        ("price",          "Ваша актуальная цена продажи (число без пробелов). Обязательно."),
        ("oldprice",       "Зачёркнутая/старая цена. Оставьте пустым, если нет скидки."),
        ("stock",          "Остаток на складе в штуках. 0 = нет в наличии."),
        ("",               ""),
        ("⚠ Как обновлять", "1. Отредактируйте цены и остатки в колонках price и stock."),
        ("",               "2. Сохраните файл."),
        ("",               "3. Запустите: python baxi_to_yandex_yml.py"),
        ("",               "4. Готовый фид: yandex_feed.yml"),
    ]

    hf = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    hfill = PatternFill("solid", start_color=BLUE)

    for i, (a, b) in enumerate(guide, 1):
        ca = ws2.cell(i, 1, a)
        cb = ws2.cell(i, 2, b)
        if i == 1:
            ca.font = cb.font = hf
            ca.fill = cb.fill = hfill
        else:
            ca.font = Font(name="Arial", size=10, bold=bool(a))
            cb.font = Font(name="Arial", size=10)
        if i % 2 == 0:
            ca.fill = cb.fill = PatternFill("solid", start_color=GREY)
        ca.alignment = cb.alignment = left

    wb.save(path)
    print(f"✅ Excel-шаблон сохранён: {path}  ({len(offers)} товаров)")


# ══════════════════════════════════════════════════════════════
#  ШАГ 3 — Загрузка Excel-переопределений
# ══════════════════════════════════════════════════════════════

def load_excel_overrides(path: str) -> dict:
    """
    Читает Excel и возвращает словарь {id: {price, oldprice, stock}}.
    """
    # Строка 1 = заголовки (field names), строка 2 = подсказки (skiprows=[1])
    df = pd.read_excel(path, sheet_name=SHEET_NAME, dtype={"id": str}, skiprows=[1])
    df.columns = df.columns.str.strip()

    overrides = {}
    for _, row in df.iterrows():
        oid = str(row.get("id", "")).strip()
        if not oid:
            continue
        price    = row.get("price",    "")
        oldprice = row.get("oldprice", "")
        stock    = row.get("stock",    0)

        overrides[oid] = {
            "price":    str(int(float(price)))    if pd.notna(price)    and str(price).strip()    else None,
            "oldprice": str(int(float(oldprice))) if pd.notna(oldprice) and str(oldprice).strip() else None,
            "stock":    int(float(stock))         if pd.notna(stock)    else 0,
        }

    print(f"✅ Excel загружен: {len(overrides)} позиций")
    return overrides


# ══════════════════════════════════════════════════════════════
#  ШАГ 4 — Сборка Яндекс YML
# ══════════════════════════════════════════════════════════════

def build_yandex_yml(catalog: dict, overrides: dict,
                     shop_name: str, shop_company: str,
                     shop_url: str) -> bytes:
    """
    Собирает YML-фид по стандарту Яндекс Маркета.
    Поля name, company, url берутся из аргументов (ваш магазин),
    остальные данные — из каталога BAXI с подменой цен/остатков из Excel.
    """
    now = datetime.now(tz=timezone(timedelta(hours=3)))
    date_str = now.strftime("%Y-%m-%dT%H:%M+03:00")

    root = etree.Element("yml_catalog", date=date_str)
    shop = etree.SubElement(root, "shop")

    # Источник данных + ваши реквизиты
    src = catalog["shop"]
    etree.SubElement(shop, "name").text    = shop_name    or src.get("name", "")
    etree.SubElement(shop, "company").text = shop_company or src.get("company", "")
    etree.SubElement(shop, "url").text     = shop_url     or src.get("url", "")

    # ── Валюты ──────────────────────────────────────────────
    currencies_el = etree.SubElement(shop, "currencies")
    etree.SubElement(currencies_el, "currency", id="RUB", rate="1")

    # ── Категории ────────────────────────────────────────────
    cats_el = etree.SubElement(shop, "categories")
    for cid, cdata in catalog["categories"].items():
        attrs = {"id": cid}
        if cdata.get("parentId"):
            attrs["parentId"] = cdata["parentId"]
        etree.SubElement(cats_el, "category", **attrs).text = cdata["name"]

    # ── Офферы ───────────────────────────────────────────────
    offers_el = etree.SubElement(shop, "offers")

    stats = {"total": 0, "in_stock": 0, "price_updated": 0, "stock_updated": 0}

    for o in catalog["offers"]:
        oid = o["id"]
        ov  = overrides.get(oid, {})

        # Финальные значения цены и остатка
        price    = ov.get("price")    or o.get("price")    or ""
        oldprice = ov.get("oldprice") or o.get("oldprice") or ""
        stock    = ov.get("stock") if "stock" in ov else int(o.get("count") or 0)

        available = "true" if stock > 0 else "false"
        stats["total"] += 1
        if stock > 0:
            stats["in_stock"] += 1
        if ov.get("price"):
            stats["price_updated"] += 1
        if "stock" in ov:
            stats["stock_updated"] += 1

        offer_el = etree.SubElement(offers_el, "offer",
                                    id=oid, available=available)

        # Обязательные поля Яндекс Маркета
        _sub(offer_el, "name",        o["name"])
        _sub(offer_el, "vendor",      o["vendor"])
        _sub(offer_el, "vendorCode",  o["vendorCode"])
        _sub(offer_el, "url",         o["url"])

        if price:
            etree.SubElement(offer_el, "price").text = price
        if oldprice:
            etree.SubElement(offer_el, "oldprice").text = oldprice

        etree.SubElement(offer_el, "currencyId").text = o.get("currencyId", "RUB")
        _sub(offer_el, "categoryId",  o["categoryId"])
        etree.SubElement(offer_el, "count").text = str(stock)

        # Картинки (до 10 по стандарту ЯМ)
        for pic in o.get("pictures", [])[:10]:
            if pic:
                etree.SubElement(offer_el, "picture").text = pic

        # Описание (CDATA если есть HTML)
        if o.get("description"):
            desc_el = etree.SubElement(offer_el, "description")
            desc_el.text = o["description"]

        # Штрихкод
        _sub(offer_el, "barcode",     o.get("barcode", ""))

        # Габариты и вес
        _sub(offer_el, "weight",      o.get("weight", ""))
        _sub(offer_el, "dimensions",  o.get("dimensions", ""))

        # Гарантийный срок
        _sub(offer_el, "warranty_days", o.get("warranty_days", ""))

        # Характеристики <param>
        for p in o.get("params", []):
            if p["value"]:
                attrs = {"name": p["name"]}
                if p.get("unit"):
                    attrs["unit"] = p["unit"]
                etree.SubElement(offer_el, "param", **attrs).text = p["value"]

    # Статистика в комментарии
    root.insert(0, etree.Comment(
        f" Сгенерировано: {now.strftime('%Y-%m-%d %H:%M')} МСК | "
        f"Источник: {SOURCE_URL} | "
        f"Товаров: {stats['total']} | В наличии: {stats['in_stock']} | "
        f"Обновлено цен: {stats['price_updated']} | Обновлено остатков: {stats['stock_updated']} "
    ))

    print(f"\n📊 Статистика фида:")
    print(f"   Всего товаров:      {stats['total']}")
    print(f"   В наличии:          {stats['in_stock']}")
    print(f"   Нет в наличии:      {stats['total'] - stats['in_stock']}")
    print(f"   Цен из Excel:       {stats['price_updated']}")
    print(f"   Остатков из Excel:  {stats['stock_updated']}")

    return etree.tostring(root, pretty_print=True,
                          xml_declaration=True, encoding="UTF-8")


def _sub(parent, tag, text):
    """Добавляет дочерний элемент, если text не пустой."""
    if text:
        etree.SubElement(parent, tag).text = str(text)


# ══════════════════════════════════════════════════════════════
#  CLI
# ══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="BAXI → Яндекс Маркет YML | с обновлением цен и остатков из Excel",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--init", action="store_true",
                        help="Скачать каталог и создать Excel-шаблон")
    parser.add_argument("-x", "--excel",  default=EXCEL_FILE,
                        help=f"Путь к Excel-файлу (по умолчанию: {EXCEL_FILE})")
    parser.add_argument("-o", "--output", default=OUTPUT_FILE,
                        help=f"Путь к выходному YML (по умолчанию: {OUTPUT_FILE})")
    parser.add_argument("-s", "--source", default=SOURCE_URL,
                        help="URL источника XML (по умолчанию: baxi.ru/catalog.xml)")
    parser.add_argument("--shop-name",    default=SHOP_NAME)
    parser.add_argument("--shop-company", default=SHOP_COMPANY)
    parser.add_argument("--shop-url",     default=SHOP_URL)
    args = parser.parse_args()

    # ── Режим инициализации ──────────────────────────────────
    if args.init:
        print("=" * 60)
        print("  ИНИЦИАЛИЗАЦИЯ: скачиваю каталог и создаю Excel-шаблон")
        print("=" * 60)
        xml_bytes = fetch_source(args.source)
        catalog   = parse_source_xml(xml_bytes)
        create_excel_template(catalog["offers"], args.excel)
        print(f"\n✅ Готово! Теперь:")
        print(f"   1. Откройте {args.excel}")
        print(f"   2. Заполните цены (price) и остатки (stock)")
        print(f"   3. Запустите: python baxi_to_yandex_yml.py")
        return

    # ── Режим генерации YML ──────────────────────────────────
    if not Path(args.excel).exists():
        print(f"❌ Файл {args.excel} не найден.")
        print(f"   Сначала создайте шаблон: python {sys.argv[0]} --init")
        sys.exit(1)

    print("=" * 60)
    print("  ГЕНЕРАЦИЯ YML-ФИДА для Яндекс Маркета")
    print("=" * 60)

    xml_bytes = fetch_source(args.source)
    catalog   = parse_source_xml(xml_bytes)
    overrides = load_excel_overrides(args.excel)

    yml_bytes = build_yandex_yml(
        catalog, overrides,
        shop_name=args.shop_name,
        shop_company=args.shop_company,
        shop_url=args.shop_url,
    )

    Path(args.output).write_bytes(yml_bytes)
    size_kb = len(yml_bytes) / 1024
    print(f"\n✅ Фид сохранён: {args.output}  ({size_kb:.1f} КБ)")
    print(f"   Загрузите его в личный кабинет Яндекс Маркета →")
    print(f"   Товары → Автоматизация → Обновлять по ссылке")


if __name__ == "__main__":
    main()
