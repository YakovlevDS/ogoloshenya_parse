import json
import re
import sys

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0 Safari/537.36"
    ),
    "Accept-Language": "uk-UA,uk;q=0.9,ru;q=0.8",
}


def load_page(url):
    resp = requests.get(url, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    return BeautifulSoup(resp.text, "html.parser")


def find_json_ld(soup):
    """Ищем структурированные данные Product в блоках ld+json."""
    for tag in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(tag.string or "")
        except json.JSONDecodeError:
            continue
        items = data if isinstance(data, list) else [data]
        for item in items:
            if isinstance(item, dict) and item.get("@type") in ("Product", "Offer"):
                return item
    return {}


def text_of(soup, selector):
    node = soup.select_one(selector)
    return node.get_text("\n", strip=True) if node else ""


def parse_ad(url):
    soup = load_page(url)
    ld = find_json_ld(soup)
    offers = ld.get("offers", {}) if isinstance(ld.get("offers"), dict) else {}

    title = ld.get("name") or text_of(soup, "h4, h1")
    description = ld.get("description") or text_of(
        soup, '[data-cy="ad_description"]'
    )
    price = offers.get("price") or text_of(soup, '[data-testid="ad-price-container"]')
    currency = offers.get("priceCurrency", "")
    city = (
        offers.get("areaServed", {}).get("name", "")
        if isinstance(offers.get("areaServed"), dict)
        else ""
    )
    images = ld.get("image") or []
    if isinstance(images, str):
        images = [images]

    # Параметры вида «Состояние: Б/у» из блока параметров
    params = {}
    for p in soup.select('[data-testid="main"] ul li, [data-cy="ad-params"] li'):
        line = p.get_text(" ", strip=True)
        if ":" in line:
            key, value = line.split(":", 1)
            params[key.strip()] = value.strip()

    seller = text_of(soup, '[data-testid="user-profile-user-name"]')
    ad_id = re.search(r"ID([A-Za-z0-9]+)\.html", url)

    rows = [
        ("Ссылка", url),
        ("ID объявления", ad_id.group(1) if ad_id else ""),
        ("Заголовок", title),
        ("Цена", f"{price} {currency}".strip()),
        ("Город", city),
        ("Продавец", seller),
        ("Описание", description),
        ("Фото", "\n".join(images)),
    ]
    rows.extend(params.items())
    return rows


def save_xlsx(rows, filename="ad.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Объявление"
    ws.append(["Поле", "Значение"])
    for key, value in rows:
        ws.append([key, value])
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 100
    wb.save(filename)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Использование: python parser.py <ссылка на объявление>")
        sys.exit(1)
    rows = parse_ad(sys.argv[1])
    save_xlsx(rows)
    print("Готово, файл ad.xlsx сохранён")
