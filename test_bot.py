import json
from googleapiclient.discovery import build
from oauth2client.service_account import ServiceAccountCredentials

# --- НАСТРОЙКИ ---
CREDENTIALS_FILE = 'avantsheetbot-61fbd2b62c8d.json'  # Путь к ключу
SPREADSHEET_ID = '1aZhBUlaZsU9JeBdkXm1__qiaKMOU8hgZzgQeQguAKRA'  # ID из URL таблицы
RANGE_START = 'Sheet1!A1'  # Лист и стартовая ячейка
JSON_FILE_PATH = 'data.json'  # Ваш JSON файл

# 1. Загружаем JSON
with open(JSON_FILE_PATH, 'r', encoding='utf-8') as f:
    json_data = json.load(f)

# 2. Преобразуем JSON в двумерный массив для Sheets
# Если JSON — список объектов, берём ключи первого объекта как заголовки
if isinstance(json_data, list) and len(json_data) > 0:
    headers = list(json_data[0].keys())
    rows = [headers]  # Первая строка — заголовки
    for item in json_data:
        rows.append([item.get(h, '') for h in headers])
else:
    # Если структура другая, адаптируйте под неё
    raise ValueError("Ожидается непустой массив объектов")

# 3. Авторизация
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']
creds = ServiceAccountCredentials.from_json_keyfile_name(CREDENTIALS_FILE, SCOPES)
service = build('sheets', 'v4', credentials=creds)

# 4. Запись
body = {'values': rows}
result = service.spreadsheets().values().update(
    spreadsheetId=SPREADSHEET_ID,
    range=RANGE_START,
    valueInputOption='RAW',
    body=body
).execute()

body = {
    "requests": [
        {
            "updateCells": {
                "range": {
                    "sheetId": 0,  # Замените на ваш sheetId
                    "startRowIndex": 1,  # Строка 2 (отсчёт с 0)
                    "endRowIndex": 2,
                    "startColumnIndex": 1,  # Столбец B
                    "endColumnIndex": 2
                },
                "rows": [{
                    "values": [{
                        "note": "Это примечание, добавленное ботом"
                    }]
                }],
                "fields": "note"
            }
        }
    ]
}
service.spreadsheets().batchUpdate(spreadsheetId=SPREADSHEET_ID, body=body).execute()

print(f"Обновлено ячеек: {result.get('updatedCells')}")