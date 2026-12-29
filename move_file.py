import os
import shutil
from datetime import datetime
from pathlib import Path

DOWNLOADS_DIR = Path(r"C:\Users\Spedition5\Downloads")
TARGET_DIR = Path(r"D:\bot_project")
KEYWORD = "Общий"


def find_latest_xlsx(directory: Path, keyword: str) -> Path | None:
    candidates = [
        p for p in directory.glob("*.xlsx")
        if keyword.lower() in p.name.lower() and not p.name.startswith("~$")
    ]
    if not candidates:
        return None
    return max(candidates, key=lambda p: p.stat().st_mtime)


def main():
    latest = find_latest_xlsx(DOWNLOADS_DIR, KEYWORD)
    if latest is None:
        raise SystemExit(f"❌ В {DOWNLOADS_DIR} не найден .xlsx с '{KEYWORD}' в названии")

    mtime = datetime.fromtimestamp(latest.stat().st_mtime)
    new_name = f"raw_statisctics_data_{mtime.strftime('%d_%m_%Y_%H_%M')}.xlsx"
    target = TARGET_DIR / new_name

    TARGET_DIR.mkdir(parents=True, exist_ok=True)
    if target.exists():
        target.unlink()  # перезаписать, если файл с такой датой уже есть

    shutil.move(str(latest), str(target))
    print(f"✅ {latest.name} → {target}")


if __name__ == "__main__":
    main()