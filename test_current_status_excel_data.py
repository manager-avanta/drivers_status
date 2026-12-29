from dataclasses import dataclass
from datetime import datetime, timedelta, time as dt_time
from pathlib import Path
from typing import Optional, List
import pandas as pd
import re
from googleapiclient.discovery import build
from oauth2client.service_account import ServiceAccountCredentials
import math

# --- Списки для фильтрации ---
BLACK_LIST = {"LB0084E РЕФ", "Lada Largus 0408KT-1", "А0994К-1 РЕФ", "А0996К-1 РЕФ", "А1677К-1 РЕФ"}
TRUCK_BRENDS_FILTER = ("SITRAK", "SCANIA", "MAN", "DAF")
TEST_DATA = 'merged.xlsx'

# Предкомпилированный паттерн: ищем любое из слов без учёта регистра
_TRUCK_PATTERN = re.compile(
    "|".join(map(re.escape, TRUCK_BRENDS_FILTER)),
    re.IGNORECASE,
)

@dataclass
class Record:
    """Одна строка таблицы как объект."""
    object_name: str                 # A — Объект
    date: Optional[object]           # B — Дата
    location: Optional[str]          # C — Место
    coordinates: Optional[str]        # D — Координаты
    speed: Optional[float]           # E — Скорость
    start_time: Optional[object]     # F — Время начала
    end_time: Optional[object]       # G — Время завершения
    can_mileage_km: Optional[float]  # H — Пробег CAN, км

    def __repr__(self) -> str:
        return (
            f"Record(object={self.object_name!r}, "
            f"start={self.start_time}, end={self.end_time}, "
            f"mileage={self.can_mileage_km})"
        )

    def is_valid(self) -> bool:
        """Базовая проверка: объект заполнен и пробег — число."""
        return bool(self.object_name) and self.can_mileage_km is not None


def normalize_name(raw_name: str) -> Optional[str]:
    """
    Постобработка названия объекта.
    Возвращает нормализованную строку или None, если запись нужно удалить.
    """
    name = str(raw_name).strip()

    # 1) Удалить записи, точно совпадающие с blackList
    if name in BLACK_LIST:
        return None

     # 2) Удалить из строки слова из truckBrendsFilter
    name = _TRUCK_PATTERN.sub("", name)

    # 3) Удалить все пробелы
    name = name.replace(" ", "")

    # Если после очистки ничего не осталось — тоже отбрасываем
    if not name:
        return None

    return name

def _to_float(val) -> Optional[float]:
    if pd.isna(val):
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return None

def _to_str(val) -> Optional[str]:
    if pd.isna(val):
        return None
    s = str(val).strip()
    return s or None

def parse_excel(file_path: str, sheet_name=0) -> List[Record]:
    p = Path(file_path)
    if not p.exists():
        raise FileNotFoundError(f"Файл не найден: {p.resolve()}")

    df = pd.read_excel(p, sheet_name=sheet_name, header=None)

    records: List[Record] = []

    # 2-я строка Excel = индекс 1 (первая строка — заголовки)
    for idx in range(1, len(df)):
        obj = df.iloc[idx, 0]  # A

        if pd.isna(obj):
            continue
        if str(obj).strip().lower().startswith("итого"):
            break

        normalized = normalize_name(obj)
        if normalized is None:
            continue  # запись отфильтрована

        records.append(
            Record(
                object_name=normalized,
                date=df.iloc[idx, 1],          # B — Дата
                location=_to_str(df.iloc[idx, 2]),   # C — Место
                coordinates=_to_str(df.iloc[idx, 3]), # D — Координаты
                speed=_to_float(df.iloc[idx, 4]),    # E — Скорость
                start_time=df.iloc[idx, 5],    # F — Время начала
                end_time=df.iloc[idx, 6],      # G — Время завершения
                can_mileage_km=_to_float(df.iloc[idx, 7]),  # H — Пробег CAN, км
            )
        )

    return records

now = datetime.now()

def to_datetime(val, now_dt):
    """Преобразует строку 'HH:MM:SS' или datetime в datetime на дате now_dt."""
    if isinstance(val, datetime):
        return val
    if isinstance(val, dt_time):
        return datetime.combine(now_dt.date(), val)
    if isinstance(val, str):
        try:
            t = datetime.strptime(val.strip(), "%H:%M:%S").time()
            return datetime.combine(now_dt.date(), t)
        except ValueError:
            return None
    return None  # nan, None и прочее

if __name__ == "__main__":
    data = parse_excel(TEST_DATA)

    print(f"\nВсего записей: {len(data)}")
    print(f"Валидных: {sum(r.is_valid() for r in data)}")




# ----------------------------------------------------


# --- НАСТРОЙКИ ---
CREDENTIALS_FILE = 'avantsheetbot-c95877f330ca.json'  # Путь к ключу
SPREADSHEET_ID = '1aZhBUlaZsU9JeBdkXm1__qiaKMOU8hgZzgQeQguAKRA'  # ID из URL таблицы
SHEET_ID = '0'
RANGE_START = 'Sheet1!A1'  # Лист и стартовая ячейка
JSON_FILE_PATH = 'data.json'  # Ваш JSON файл
SHEET_NAME = 'Sheet1'
ROW_HEADER = 1                 # строка с названиями объектов (1-based)


# 3. Авторизация
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']
creds = ServiceAccountCredentials.from_json_keyfile_name(CREDENTIALS_FILE, SCOPES)
service = build('sheets', 'v4', credentials=creds)


meta = service.spreadsheets().get(
    spreadsheetId=SPREADSHEET_ID,
    fields="sheets.properties"
).execute()

for s in meta["sheets"]:
    p = s["properties"]
    print(p["sheetId"], p["title"])


def normalize_header(h: str) -> str:
    """Нормализация заголовка так же, как имени объекта (без пробелов)."""
    return str(h).replace(" ", "").strip()


def col_letter(idx: int) -> str:
    """0-based индекс столбца -> буква (A, B, ..., AA)."""
    s = ""
    idx += 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


# 1) Читаем строку 1 — заголовки с названиями объектов
header_resp = service.spreadsheets().values().get(
    spreadsheetId=SPREADSHEET_ID,
    range=f"{SHEET_NAME}!{ROW_HEADER}:{ROW_HEADER}"
).execute()
header = header_resp.get("values", [[]])[0]

# Карта: нормализованное имя -> 0-based индекс столбца
col_map = {}
for i, h in enumerate(header):
    if h:
        col_map[normalize_header(h)] = i

# 2) Формируем обновления значений и примечаний по records
value_updates = []
note_requests = []

records = parse_excel(TEST_DATA)

today_str = datetime.now().strftime("%d.%m")  # например "28.12"

col_a = service.spreadsheets().values().get(
    spreadsheetId=SPREADSHEET_ID,
    range=f"{SHEET_NAME}!A:A"
).execute().get("values", [])

target_row = None
for i, row in enumerate(col_a, start=1):  # i — 1-based номер строки
    if row and row[0].strip() == today_str:
        target_row = i
        break

if target_row is None:
    raise RuntimeError(f"Строка с датой {today_str} не найдена в столбце A")

for rec in records:  # <-- используем records
    key = normalize_header(rec.object_name)
    if key not in col_map:
        print(f"⚠️ Столбец для объекта {rec.object_name!r} не найден — пропуск")
        continue

    col_idx = col_map[key]
    col = col_letter(col_idx)

    start_dt = to_datetime(rec.start_time, now)
    end_dt = to_datetime(rec.end_time, now)

    start_str = start_dt.strftime("%H:%M:%S") if start_dt else ""
    end_str = end_dt.strftime("%H:%M:%S") if end_dt else ""

    if end_dt is not None:
        delta = now - end_dt
        is_driving = timedelta(0) <= delta < timedelta(hours=1)
    else:
        is_driving = False

    # Читаем текущее значение целевой ячейки
    current_resp = service.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{SHEET_NAME}!{col}{target_row}"
    ).execute()
    current_values = current_resp.get("values", [])
    existing_raw = current_values[0][0] if current_values and current_values[0] else ""

    # Убираем старые строки статуса
    MARKERS = ("старт ОК", "едет", "на паузе")
    existing_lines = [
        line for line in existing_raw.splitlines()
        if line.strip() and not any(m in line for m in MARKERS)
    ]
    existing = "\n".join(existing_lines)

    if end_str:
        status_line = f"{end_str} едет" if is_driving else f"{end_str} на паузе"
    else:
        status_line = "? едет"

    if rec.location:
        status_line = f"{status_line} {rec.location}"

    if start_str:
        start_line = f"{start_str} старт ОК"
    else:
        start_line = "? старт ОК"

    if start_line == "? старт ОК" and status_line.startswith("? едет"):
        combined = f"стоит {rec.location}" if rec.location else "стоит"
    elif existing:
        combined = f"{start_line}\n{existing}\n{status_line}"
    else:
        combined = f"{start_line}\n{status_line}"

    value_updates.append({
        "range": f"{SHEET_NAME}!{col}{target_row}",
        "values": [[combined]]
    })

    mileage_str = "" if rec.can_mileage_km is None else str(rec.can_mileage_km)
    note_requests.append({
        "updateCells": {
          "range": {
              "sheetId": SHEET_ID,
              "startRowIndex": target_row - 1,
             "endRowIndex": target_row,
             "startColumnIndex": col_idx,
              "endColumnIndex": col_idx + 1,
          },
          "rows": [{
              "values": [{
                    "note": f"Пробег CAN: {mileage_str} км"
             }]
         }],
            "fields": "note"
        }
    })



# 3) Записываем значения (одним batch-запросом)
if value_updates:
    service.spreadsheets().values().batchUpdate(
        spreadsheetId=SPREADSHEET_ID,
        body={
            "valueInputOption": "RAW",
            "data": value_updates,
        }
    ).execute()

# 4) Записываем примечания
if note_requests:
    service.spreadsheets().batchUpdate(
        spreadsheetId=SPREADSHEET_ID,
        body={"requests": note_requests}
    ).execute()

print(f"Записано ячеек: {len(value_updates)}, примечаний: {len(note_requests)}")