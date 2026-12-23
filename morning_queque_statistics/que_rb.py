import requests
from datetime import datetime

url = "https://belarusborder.by/info/checkpoint?token=bts47d5f-6420-4f74-8f78-42e8e4370cc4"

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ru-RU,ru;q=0.9,en;q=0.8",
    "Connection": "close",
}

session = requests.Session()
session.trust_env = False

r = session.get(url, headers=headers, timeout=15)
data = r.json()

now = datetime.now().strftime("%d.%m.%Y %H:%M")

for cp in data["result"]:
    if cp["name"] == "Козловичи":
        print(f"по статусу на {now}")
        print(f"в очереди на выезд из РБ {cp['countTruck']} авто в очереди")
        break