import subprocess
import sys

def run_script(path):
    """Запускает скрипт и возвращает его stdout (или сообщение об ошибке)."""
    try:
        result = subprocess.run(
            [sys.executable, path],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=60,
        )
        if result.returncode != 0:
            return f"[Ошибка {path}]\n{result.stderr.strip()}"
        return result.stdout.strip()
    except subprocess.TimeoutExpired:
        return f"[Таймаут {path}]"
    except FileNotFoundError:
        return f"[Файл не найден: {path}]"

print(run_script("morning_queque_statistics/que_rb.py"))
print()
print(run_script("morning_queque_statistics/que_cn.py"))