import pandas as pd
from pathlib import Path

PROJECT_DIR = Path(r"D:\bot_project")
OUT = PROJECT_DIR / "merged.xlsx"

# Пары: что искать -> на что заменять
REPLACEMENTS = {
    "Беларусь, Брест, улица Коммерческая, 28Г": "стоянка Аванта транс",
    "Беларусь, Брест, улица Коммерческая, 28В/1": "стоянка Аванта транс",
    "Беларусь, Брест, улица Коммерческая, 28Г/2": "стоянка Аванта транс",
}


def norm(s) -> str:
    """Нормализация: без учёта регистра и лишних пробелов."""
    if pd.isna(s):
        return ""
    return " ".join(str(s).split()).lower()


def find_latest(prefix: str) -> Path:
    """Самый свежий .xlsx в PROJECT_DIR, чьё имя содержит prefix."""
    candidates = [
        p for p in PROJECT_DIR.glob("*.xlsx")
        if prefix.lower() in p.name.lower() and not p.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError(f"В {PROJECT_DIR} не найден .xlsx с '{prefix}' в названии")
    return max(candidates, key=lambda p: p.stat().st_mtime)

def strip_after_second_comma(s) -> str:
    """Удаляет всё после второй запятой включительно."""
    if pd.isna(s):
        return s
    parts = str(s).split(",", 2)
    if len(parts) <= 2:
        return s
    return parts[0] + "," + parts[1].strip() if parts[1].strip() else parts[0]

COUNTRY_MAP = {
    "Беларусь": "BY",
    "Россия": "RU",
    "Польша": "PL",
    "Казахстан": "KZ",
    "Китай": "CN",
}


def shorten_country(s):
    """Заменяет название страны в начале строки на код."""
    if pd.isna(s):
        return s
    text = str(s).strip()
    for name, code in COUNTRY_MAP.items():
        if text.lower().startswith(name.lower()):
            return code + text[len(name):]
    return text

def main():
    file1 = find_latest("raw_position_data")
    file2 = find_latest("raw_mileage_data")
    print(f"FILE1: {file1.name}")
    print(f"FILE2: {file2.name}")

    df1 = pd.read_excel(file1)
    df2 = pd.read_excel(file2)

    key1 = df1.columns[0]
    key2 = df2.columns[0]

    merged = pd.merge(df1, df2, left_on=key1, right_on=key2,
                      how="outer", suffixes=("", "_2"))

    if key1 != key2:
        merged = merged.drop(columns=[key2])

    # Нормализованный словарь замен
    repl_norm = {norm(k): v for k, v in REPLACEMENTS.items()}

    # Замена в столбце "Место"
    if "Место" in merged.columns:
        merged["Место"] = merged["Место"].apply(
            lambda x: repl_norm.get(norm(x), x)
        )
        merged["Место"] = merged["Место"].apply(strip_after_second_comma)
        merged["Место"] = merged["Место"].apply(shorten_country)
    else:
        print("⚠️ Столбец 'Место' не найден. Доступные столбцы:",
              merged.columns.tolist())

    try:
        merged.to_excel(OUT, index=False)
        print(f"✅ Объединено строк: {len(merged)} → {OUT}")
    except PermissionError:
        print(f"⚠️ Невозможно записать в {OUT}: файл открыт в Excel? Закройте и повторите.")


if __name__ == "__main__":
    main()