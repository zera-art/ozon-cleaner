import os
import sys
import re
import json
import time
import logging
from collections import defaultdict
from datetime import datetime

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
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
EXCEL_FILE  = "товары.xlsx"
BACKUP_FILE = "backup.json"
LOG_FILE    = "ozon_log.txt"
ATTR_DESCRIPTION  = 4191
ATTR_RICH_CONTENT = 11254
COMPOSITION_MARKERS = ["Состав:", "В составе:", "Ingredients:"]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ── API helpers ────────────────────────────────────────────────

def check_env():
    missing = [k for k, v in {"CLIENT_ID": CLIENT_ID, "API_KEY": API_KEY}.items() if not v]
    if missing:
        raise SystemExit(f"Не заданы переменные в .env: {', '.join(missing)}")


def get_all_products() -> list[dict]:
    products, last_id, page = [], "", 1
    while True:
        resp = requests.post(
            f"{BASE_URL}/v3/product/list",
            headers=HEADERS,
            json={"filter": {}, "last_id": last_id, "limit": 1000},
        )
        resp.raise_for_status()
        data = resp.json()
        items = data.get("result", {}).get("items", [])
        products.extend(items)
        log.info(f"Страница {page}: {len(items)} товаров (всего {len(products)})")
        last_id = data.get("result", {}).get("last_id", "")
        if not items or not last_id:
            break
        page += 1
    return products


def build_category_map() -> dict[int, str]:
    resp = requests.post(
        f"{BASE_URL}/v1/description-category/tree",
        headers=HEADERS,
        json={"language": "RU"},
    )
    resp.raise_for_status()
    cat_map: dict[int, str] = {}

    def walk(nodes: list, parent: str = ""):
        for node in nodes:
            cid  = node.get("description_category_id")
            name = node.get("category_name", "")
            full = f"{parent} / {name}" if parent else name
            if cid:
                cat_map[cid] = full
            for child in node.get("children", []):
                walk([child], full)

    walk(resp.json().get("result", []))
    return cat_map


def fetch_attributes_batch(product_ids: list[int]) -> list[dict]:
    try:
        resp = requests.post(
            f"{BASE_URL}/v4/product/info/attributes",
            headers=HEADERS,
            json={
                "filter": {"product_id": [str(p) for p in product_ids]},
                "limit": len(product_ids),
            },
        )
        resp.raise_for_status()
        return resp.json().get("result", [])
    except requests.HTTPError as e:
        log.warning(f"Ошибка v4/attributes: {e}")
        return []


def update_product_content(product_id: int, offer_id: str, new_desc: str, new_rich: str) -> bool:
    payload = {
        "items": [{
            "product_id": product_id,
            "attributes": [
                {"id": ATTR_DESCRIPTION,  "complex_id": 0, "values": [{"value": new_desc}]},
                {"id": ATTR_RICH_CONTENT, "complex_id": 0, "values": [{"value": new_rich}]},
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
        log.error(f"[ОШИБКА] offer_id={offer_id}: {e} | {e.response.text}")
        return False


# ── Бизнес-логика ──────────────────────────────────────────────

def get_attr_value(attributes: list[dict], attr_id: int) -> str:
    for a in attributes:
        if a.get("attribute_id") == attr_id:
            vals = a.get("values", [])
            return vals[0].get("value", "") if vals else ""
    return ""


def extract_composition(html_desc: str) -> str:
    if not html_desc:
        return ""
    li_blocks = re.findall(r"<li[^>]*>(.*?)</li>", html_desc, re.DOTALL | re.IGNORECASE)
    for block in li_blocks:
        plain = re.sub(r"<[^>]+>", "", block).strip()
        for marker in COMPOSITION_MARKERS:
            if marker in plain:
                return plain[plain.find(marker):].strip()
    plain = re.sub(r"<[^>]+>", " ", html_desc)
    plain = re.sub(r"\s+", " ", plain).strip()
    for marker in COMPOSITION_MARKERS:
        idx = plain.find(marker)
        if idx != -1:
            text = plain[idx:]
            m = re.search(r"\.\s", text[len(marker):])
            if m:
                return text[: len(marker) + m.start() + 1].strip()
            return text[:600].strip()
    return ""


def build_all_records(raw_products: list[dict], cat_map: dict[int, str]) -> list[dict]:
    all_ids = [p["product_id"] for p in raw_products if p.get("product_id")]
    total = len(all_ids)
    attr_items: list[dict] = []
    for i in range(0, total, 100):
        batch = all_ids[i : i + 100]
        attr_items.extend(fetch_attributes_batch(batch))
        log.info(f"  Атрибуты: {min(i + 100, total)}/{total}")
    attr_by_id = {item["id"]: item for item in attr_items}
    records = []
    for p in raw_products:
        pid = p.get("product_id")
        if not pid or pid not in attr_by_id:
            continue
        item  = attr_by_id[pid]
        attrs = item.get("attributes", [])
        desc  = get_attr_value(attrs, ATTR_DESCRIPTION)
        rich  = get_attr_value(attrs, ATTR_RICH_CONTENT)
        cat_id   = item.get("description_category_id")
        cat_name = cat_map.get(cat_id, str(cat_id) if cat_id else "unknown")
        records.append({
            "product_id":          pid,
            "offer_id":            item.get("offer_id", p.get("offer_id", "")),
            "name":                item.get("name", ""),
            "category":            cat_name,
            "description_original":   desc,
            "rich_content_original":  rich,
            "composition_extracted":  extract_composition(desc),
        })
    return records


# ── Выбор категорий ────────────────────────────────────────────

def pick_categories(records: list[dict]) -> list[str]:
    by_cat: dict[str, int] = defaultdict(int)
    for r in records:
        by_cat[r["category"]] += 1
    categories = sorted(by_cat.items(), key=lambda x: -x[1])

    print(f"\n{'#':<5} {'Категория':<60} {'Товаров'}")
    print("-" * 72)
    for i, (name, cnt) in enumerate(categories, 1):
        display = name[:57] + "..." if len(name) > 60 else name
        print(f"{i:<5} {display:<60} {cnt}")

    print("\nНомера категорий через запятую (или 'all'):")
    raw = input("> ").strip()
    if raw.lower() == "all":
        return [n for n, _ in categories]
    chosen = []
    for part in raw.split(","):
        part = part.strip()
        if part.isdigit():
            idx = int(part) - 1
            if 0 <= idx < len(categories):
                chosen.append(categories[idx][0])
            else:
                print(f"  Предупреждение: номер {part} вне диапазона")
    return chosen


# ── Excel экспорт / импорт ─────────────────────────────────────

def export_to_excel(records: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Товары"

    # Стили
    header_font   = Font(bold=True, color="FFFFFF")
    header_fill   = PatternFill("solid", fgColor="2F5496")
    yes_fill      = PatternFill("solid", fgColor="E2EFDA")  # светло-зелёный
    no_fill       = PatternFill("solid", fgColor="FCE4D6")  # светло-красный
    center_align  = Alignment(horizontal="center", vertical="center", wrap_text=False)
    left_align    = Alignment(horizontal="left",   vertical="center", wrap_text=False)

    headers = ["№", "offer_id", "Название", "Категория",
               "Есть описание", "Есть рич-контент", "Действие с описанием"]
    col_widths = [5, 22, 52, 45, 16, 18, 38]

    for col, (header, width) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font   = header_font
        cell.fill   = header_fill
        cell.alignment = center_align
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"

    for row_idx, r in enumerate(records, 2):
        has_desc = "Да" if r["description_original"] else "Нет"
        has_rich = "Да" if r["rich_content_original"] else "Нет"
        comp     = r["composition_extracted"]
        action   = (f"СОСТАВ: {comp[:60]}" if comp else "ОЧИСТИТЬ ПОЛНОСТЬЮ")

        values = [
            row_idx - 1,
            r["offer_id"],
            r["name"],
            r["category"],
            has_desc,
            has_rich,
            action,
        ]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=value)
            cell.alignment = center_align if col in (1, 5, 6) else left_align

        # Подсветка колонок "есть/нет"
        ws.cell(row_idx, 5).fill = yes_fill if has_desc == "Да" else no_fill
        ws.cell(row_idx, 6).fill = yes_fill if has_rich == "Да" else no_fill

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    wb.save(EXCEL_FILE)
    log.info(f"Excel сохранён: {EXCEL_FILE} ({len(records)} строк)")


def read_excel_offer_ids() -> list[str]:
    """Прочитать offer_id из оставшихся строк файла (колонка B)."""
    if not os.path.exists(EXCEL_FILE):
        raise SystemExit(f"Файл {EXCEL_FILE} не найден.")
    wb = openpyxl.load_workbook(EXCEL_FILE, read_only=True, data_only=True)
    ws = wb.active
    offer_ids = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        val = row[1]  # колонка B = offer_id
        if val is not None and str(val).strip():
            offer_ids.append(str(val).strip())
    wb.close()
    return offer_ids


# ── Бэкап и обработка ─────────────────────────────────────────

def save_backup(records: list[dict]) -> None:
    data = {
        "created_at": datetime.now().isoformat(),
        "count": len(records),
        "items": [
            {
                "product_id":           r["product_id"],
                "offer_id":             r["offer_id"],
                "name":                 r["name"],
                "category":             r["category"],
                "description_original":  r["description_original"],
                "rich_content_original": r["rich_content_original"],
            }
            for r in records
        ],
    }
    with open(BACKUP_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    log.info(f"Бэкап сохранён: {BACKUP_FILE} ({len(records)} товаров)")


def process_products(records: list[dict], batch_size: int = 50) -> tuple[int, int]:
    success = errors = 0
    for batch_start in range(0, len(records), batch_size):
        batch = records[batch_start : batch_start + batch_size]
        log.info(f"--- Батч {batch_start // batch_size + 1}: {batch_start+1}–{batch_start+len(batch)} ---")
        for r in batch:
            new_desc = r["composition_extracted"] or " "
            ok = update_product_content(r["product_id"], r["offer_id"], new_desc, " ")
            if ok:
                note = f"состав: {new_desc[:60]}" if new_desc else "описание очищено"
                log.info(f"[OK] {r['offer_id']} — {note}, рич-контент удалён")
                success += 1
            else:
                errors += 1
        if batch_start + batch_size < len(records):
            time.sleep(1)
    return success, errors


# ── main ───────────────────────────────────────────────────────

def main():
    check_env()
    log.info("=" * 60)
    log.info(f"Старт: {datetime.now()}")

    # Шаг 1 — загрузка данных
    log.info("Загрузка списка товаров...")
    raw_products = get_all_products()
    log.info(f"Товаров на аккаунте: {len(raw_products)}")
    if not raw_products:
        print("Товары не найдены.")
        return

    log.info("Загрузка справочника категорий...")
    cat_map = build_category_map()

    log.info("Загрузка атрибутов (описания, рич-контент)...")
    all_records = build_all_records(raw_products, cat_map)
    log.info(f"Записей загружено: {len(all_records)}")

    # Шаг 2 — выбор категорий
    chosen_cats = pick_categories(all_records)
    if not chosen_cats:
        print("Категории не выбраны. Выход.")
        return

    filtered = [r for r in all_records if r["category"] in set(chosen_cats)]
    if not filtered:
        print("В выбранных категориях нет товаров.")
        return

    # Шаг 3 — экспорт в Excel + бэкап
    log.info(f"Экспорт {len(filtered)} товаров → {EXCEL_FILE}")
    export_to_excel(filtered)
    save_backup(filtered)

    print(f"""
┌─────────────────────────────────────────────────────────┐
│  Файл сохранён: {EXCEL_FILE:<40}│
│                                                         │
│  Что делать дальше:                                     │
│  1. Откройте файл в Excel                               │
│  2. Удалите строки товаров которые НЕ нужно трогать     │
│  3. Сохраните файл (Ctrl+S)                             │
│  4. Вернитесь сюда и нажмите Enter                      │
└─────────────────────────────────────────────────────────┘""")
    input("\nГотово? Нажмите Enter для продолжения...")

    # Шаг 4 — читаем что осталось в файле
    remaining_ids = read_excel_offer_ids()
    if not remaining_ids:
        print("В файле не осталось товаров. Выход.")
        return

    remaining_set = set(remaining_ids)
    to_process = [r for r in filtered if r["offer_id"] in remaining_set]

    removed = len(filtered) - len(to_process)
    print(f"\nИз файла: {len(to_process)} товаров к обработке, {removed} исключено вами.")

    # Сводка
    has_comp = sum(1 for r in to_process if r["composition_extracted"])
    no_comp  = len(to_process) - has_comp
    print(f"""
{'─' * 55}
К обработке: {len(to_process)} товаров
  • описание сохранит состав:      {has_comp}
  • описание будет очищено:        {no_comp}
  • рич-контент будет удалён:      {len(to_process)}
  • бэкап для восстановления:      {BACKUP_FILE}
{'─' * 55}""")
    confirm = input("Продолжить? (да/нет): ").strip().lower()
    if confirm not in ("да", "yes", "y", "д"):
        print("Отменено.")
        return

    # Шаг 5 — обработка
    success, errors = process_products(to_process)

    log.info("=" * 60)
    log.info(f"Итог: OK={success}, ошибок={errors}")
    log.info(f"Конец: {datetime.now()}")
    print(f"\nГотово. Обработано: {success}, ошибок: {errors}. Лог: {LOG_FILE}")


if __name__ == "__main__":
    main()
