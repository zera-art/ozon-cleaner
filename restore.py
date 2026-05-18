"""
restore.py — восстановление описаний и рич-контента из backup.json

Использование:
    python restore.py            — интерактивный выбор товаров
    python restore.py all        — восстановить всё без вопросов
"""

import os
import sys
import json
import time
import logging
from datetime import datetime

import requests
from dotenv import load_dotenv

if sys.stdout.encoding != "utf-8":
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if sys.stderr.encoding != "utf-8":
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

load_dotenv()

CLIENT_ID = os.getenv("CLIENT_ID")
API_KEY = os.getenv("API_KEY")

BASE_URL = "https://api-seller.ozon.ru"
HEADERS = {
    "Client-Id": CLIENT_ID,
    "Api-Key": API_KEY,
    "Content-Type": "application/json",
}
BACKUP_FILE = "backup.json"
LOG_FILE = "ozon_log.txt"
ATTR_DESCRIPTION = 4191
ATTR_RICH_CONTENT = 11254

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


def check_env():
    missing = [k for k, v in {"CLIENT_ID": CLIENT_ID, "API_KEY": API_KEY}.items() if not v]
    if missing:
        raise SystemExit(f"Не заданы переменные в .env: {', '.join(missing)}")


def load_backup() -> tuple[list[dict], str]:
    if not os.path.exists(BACKUP_FILE):
        raise SystemExit(f"Файл {BACKUP_FILE} не найден. Сначала запустите ozon_cleaner.py.")
    with open(BACKUP_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
    items = data.get("items", [])
    created_at = data.get("created_at", "неизвестно")
    return items, created_at


def restore_item(item: dict) -> bool:
    """Восстановить описание и рич-контент одного товара."""
    payload = {
        "items": [{
            "product_id": item["product_id"],
            "attributes": [
                {
                    "id": ATTR_DESCRIPTION,
                    "complex_id": 0,
                    "values": [{"value": item.get("description_original", "")}],
                },
                {
                    "id": ATTR_RICH_CONTENT,
                    "complex_id": 0,
                    "values": [{"value": item.get("rich_content_original", "")}],
                },
            ],
        }]
    }
    try:
        resp = requests.post(
            f"{BASE_URL}/v1/product/attributes/update",
            headers=HEADERS,
            json=payload,
        )
        resp.raise_for_status()
        return True
    except requests.HTTPError as e:
        log.error(f"[ОШИБКА] offer_id={item.get('offer_id')}: {e} | {e.response.text}")
        return False


def show_backup_table(items: list[dict]) -> None:
    col_oid  = 22
    col_desc = 14
    col_rich = 16
    col_name = 38

    header = (
        f"{'#':<5} {'offer_id':<{col_oid}} "
        f"{'Описание':<{col_desc}} {'Рич-контент':<{col_rich}} {'Название'}"
    )
    print(f"\n{header}")
    print("-" * (5 + col_oid + col_desc + col_rich + col_name + 6))

    for i, item in enumerate(items, 1):
        has_desc = "есть" if item.get("description_original") else "—"
        has_rich = "есть" if item.get("rich_content_original") else "—"
        name = item.get("name", "")
        name_s = name[:col_name - 3] + "..." if len(name) > col_name else name
        print(
            f"{i:<5} {item.get('offer_id', ''):<{col_oid}} "
            f"{has_desc:<{col_desc}} {has_rich:<{col_rich}} {name_s}"
        )


def main():
    check_env()

    items, created_at = load_backup()
    print(f"\nБэкап: {BACKUP_FILE}")
    print(f"Создан: {created_at}")
    print(f"Товаров: {len(items)}")

    # Режим командной строки: python restore.py all
    force_all = len(sys.argv) > 1 and sys.argv[1].lower() == "all"

    if force_all:
        to_restore = items
        print(f"\nРежим 'all': восстанавливаем все {len(items)} товаров.")
    else:
        show_backup_table(items)
        print()
        print("Введите номера товаров для ВОССТАНОВЛЕНИЯ через запятую,")
        print("или 'all' = восстановить все, 'none' = отмена:")
        raw = input("> ").strip().lower()

        if raw == "none":
            print("Отменено.")
            return

        if raw == "all":
            to_restore = items
        else:
            idxs = set()
            for part in raw.split(","):
                part = part.strip()
                if part.isdigit():
                    idx = int(part) - 1
                    if 0 <= idx < len(items):
                        idxs.add(idx)
                    else:
                        print(f"  Предупреждение: номер {part} вне диапазона")
            to_restore = [items[i] for i in sorted(idxs)]

    if not to_restore:
        print("Ничего не выбрано.")
        return

    # Показать что будет восстановлено
    if not force_all:
        print(f"\nБудет восстановлено {len(to_restore)} товаров:")
        for item in to_restore[:20]:
            has_d = "описание" if item.get("description_original") else ""
            has_r = "рич-контент" if item.get("rich_content_original") else ""
            parts = " + ".join(filter(None, [has_d, has_r])) or "ничего"
            print(f"  • {item.get('offer_id', '')} — {parts}")
        if len(to_restore) > 20:
            print(f"  ... и ещё {len(to_restore) - 20}")

        confirm = input("\nПродолжить? (да/нет): ").strip().lower()
        if confirm not in ("да", "yes", "y", "д"):
            print("Отменено.")
            return

    # Восстановление
    log.info("=" * 60)
    log.info(f"Восстановление {len(to_restore)} товаров — {datetime.now()}")

    success = errors = 0
    for i, item in enumerate(to_restore, 1):
        ok = restore_item(item)
        if ok:
            log.info(f"[OK] {item.get('offer_id')} восстановлен")
            success += 1
        else:
            errors += 1
        # пауза каждые 50 товаров
        if i % 50 == 0 and i < len(to_restore):
            time.sleep(1)

    log.info(f"Итог восстановления: OK={success}, ошибок={errors}")
    log.info(f"Конец: {datetime.now()}")
    print(f"\nВосстановлено: {success}, ошибок: {errors}. Лог: {LOG_FILE}")


if __name__ == "__main__":
    main()
