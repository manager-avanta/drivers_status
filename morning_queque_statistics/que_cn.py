import requests
from bs4 import BeautifulSoup
import re
from datetime import datetime

url = "https://cgr.qoldau.kz/ru/start"

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
}

session = requests.Session()
session.trust_env = False

resp = session.get(url, headers=headers, timeout=20)
soup = BeautifulSoup(resp.text, "html.parser")

MONTHS = {
    "янв": 1, "фев": 2, "мар": 3, "апр": 4,
    "май": 5, "мая": 5, "июн": 6, "июл": 7,
    "авг": 8, "сен": 9, "окт": 10, "ноя": 11, "дек": 12,
}

def parse_date(date_str):
    """'13 янв' -> '13.01'"""
    m = re.match(r"(\d+)\s+(\w+)", date_str.strip())
    if not m:
        return date_str
    day, mon = int(m.group(1)), m.group(2).lower()[:3]
    return f"{day:02d}.{MONTHS.get(mon, 0):02d}"

def is_today_holiday(row, today_day, today_month):
    """Проверяет, является ли сегодняшний день выходным в данной строке."""
    for sq in row.select(".square-chart-container .square"):
        title = sq.get("title", "")
        if "Выходной" not in title:
            continue
        m = re.search(r"на (\d+)\s+(\w+)", title)
        if not m:
            # В title может быть просто " 1 янв" без "на"
            m = re.search(r"(\d+)\s+(\w+)", title)
        if not m:
            continue
        day = int(m.group(1))
        mon = MONTHS.get(m.group(2).lower()[:3], 0)
        if day == today_day and mon == today_month:
            return True
    return False

targets = {
    "Достык - Алашанькоу": "ДОСТЫК",
    "Бахты - Покиту": "БАХТЫ",
}

today = datetime.now()
today_day, today_month = today.day, today.month

results = {}

for row in soup.select(".square-chart-row"):
    name_el = row.select_one(".square-chart-name")
    if not name_el:
        continue
    name = name_el.get_text(strip=True)
    if name not in targets:
        continue

    nearest_1 = None
    nearest_100 = None

    for sq in row.select(".square-chart-container .square"):
        title = sq.get("title", "")
        if "Выходной" in title or "не открыто" in title:
            continue

        date_m = re.search(r"на (\d+ \w+)", title)
        if not date_m:
            continue
        date = date_m.group(1)

        mrp1_m = re.search(r"за 1 МРП: (\d+)", title)
        mrp100_m = re.search(r"за 100 МРП: (\d+)", title)
        if not mrp1_m or not mrp100_m:
            continue

        mrp1 = int(mrp1_m.group(1))
        mrp100 = int(mrp100_m.group(1))

        if nearest_1 is None and mrp1 >= 1:
            nearest_1 = (date, mrp1)
        if nearest_100 is None and mrp100 >= 1:
            nearest_100 = (date, mrp100)

        if nearest_1 and nearest_100:
            break

    results[targets[name]] = {
        "1": nearest_1,
        "100": nearest_100,
        "holiday": is_today_holiday(row, today_day, today_month),
    }

# Вывод
for label in ("ДОСТЫК", "БАХТЫ"):
    data = results.get(label, {})
    print(f"{label} запись на")
    v1 = data.get("1")
    v100 = data.get("100")
    if v1:
        print(f"{parse_date(v1[0])} {v1[1]} авто")
    if v100:
        print(f"{parse_date(v100[0])} {v100[1]} авто (платная очередь)")
    print()

# Строка про запрет движения — в самом конце
dostyk_data = results.get("ДОСТЫК", {})
if dostyk_data.get("holiday"):
    print("запрет движения по Казахстану")
else:
    print("нет запретов движения по Казахстану")