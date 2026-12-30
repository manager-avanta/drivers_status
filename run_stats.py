import subprocess
import sys
from pathlib import Path

PROJECT_DIR = Path(r"D:\bot_project")

SCRIPTS = [
    "move_file_mileage.py",
    "move_file_position.py",
    "merge_files.py",
    "test_current_status_excel_data.py",
]


def main():
    forwarded = sys.argv[1:]  # всё, что передали run_stats.py

    for script in SCRIPTS:
        path = PROJECT_DIR / script
        if not path.exists():
            print(f"❌ Скрипт не найден: {path}")
            sys.exit(1)

        print(f"\n▶️ Запуск: {script}")
        result = subprocess.run(
            [sys.executable, str(path), *forwarded],
            cwd=str(PROJECT_DIR),
        )

        if result.returncode != 0:
            print(f"❌ Ошибка в {script} (код {result.returncode}). Остановка.")
            sys.exit(result.returncode)

        print(f"✅ {script} выполнен успешно")


if __name__ == "__main__":
    main()