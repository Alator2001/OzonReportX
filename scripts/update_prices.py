# -*- coding: utf-8 -*-
"""
Минимальные цены товаров в Ozon: из costs.xlsx в поле min_price и «Учитывать минимальную цену при автодобавлении
в акции» (min_price_for_auto_actions_enabled), с продлением учёта на 30 дней и проверкой по данным Ozon.
"""

import os
import sys
from pathlib import Path
from typing import List, Dict, Any

import pandas as pd
try:
    from scripts.file_lock import locked_costs
except ModuleNotFoundError:
    from file_lock import locked_costs
try:
    from scripts.file_io import read_costs_dataframe
except ModuleNotFoundError:
    from file_io import read_costs_dataframe
from dotenv import load_dotenv
try:
    from scripts.app_paths import DATA_ROOT, ENV_FILE
except ModuleNotFoundError:
    from app_paths import DATA_ROOT, ENV_FILE
try:
    from scripts import auto_actions as aa
except ModuleNotFoundError:
    import auto_actions as aa

# Загружаем переменные окружения для API Ozon
load_dotenv(ENV_FILE)
OZON_CLIENT_ID = os.getenv('OZON_CLIENT_ID')
OZON_API_KEY = os.getenv('OZON_API_KEY')

OZON_HEADERS = {
    'Client-Id': OZON_CLIENT_ID or '',
    'Api-Key': OZON_API_KEY or '',
    'Content-Type': 'application/json'
}

COSTS_FILENAME = "costs.xlsx"
COL_MIN_PRICE = "Минимальная цена продажи"


def _artikul_normalize(v):
    """Нормализация артикула для сопоставления (строка, без пробелов по краям)."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    s = str(v).strip()
    return "" if s.lower() == "nan" else s


def _normalize_offer_id(offer_id: str) -> str:
    """
    Преобразует артикул в строку без .0 (например, '1101.0' -> '1101').
    """
    try:
        return str(int(float(offer_id)))
    except (ValueError, TypeError):
        return str(offer_id).strip()


def load_costs_df(costs_path: Path) -> tuple[pd.DataFrame, str]:
    """Читает costs.xlsx, возвращает DataFrame и имя колонки с артикулами."""
    if not costs_path.exists():
        raise FileNotFoundError(f"Файл себестоимости не найден: {costs_path}")

    df = read_costs_dataframe(costs_path)
    lower_cols = {c.lower(): c for c in df.columns}
    key_col = None
    for v in ["prefix", "префикс", "код", "артикул", "offer_id"]:
        if v in lower_cols:
            key_col = lower_cols[v]
            break
    
    if not key_col:
        raise ValueError(
            "В costs.xlsx не найден столбец артикула. "
            "Ожидаются: 'артикул' (или prefix/код/offer_id)."
        )
    
    if COL_MIN_PRICE not in df.columns:
        raise ValueError(f"В costs.xlsx не найдена колонка «{COL_MIN_PRICE}». Сначала запустите расчёт рекомендуемых цен.")
    
    return df, key_col


def _send_min_prices(entries: List[Dict[str, Any]], rows_by_pid: Dict[int, Dict[str, Any]]) -> Dict[int, str]:
    """
    /v1/product/import/prices: минимальная цена и «учитывать её при автодобавлении в акции».
    В запросе всегда идут и текущие price / old_price (те же значения, что только что прочитаны, — цена не меняется):
    без них Ozon сверяет минимальную цену не с ценой товара и отвечает «MinPrice must be less or equals than Price»
    даже при min_price = price (так было 13.12.2026 у всех 55 товаров). Возвращает {product_id: ошибка}.
    """
    def send(batch: List[Dict[str, Any]], with_prices: bool) -> Dict[int, str]:
        prices = []
        for entry in batch:
            item = dict(entry)
            if with_prices:
                row = rows_by_pid.get(entry["product_id"]) or {}
                if row.get("price") is not None:
                    item["price"] = f"{row['price']:g}"
                item["old_price"] = f"{row['old_price']:g}" if row.get("old_price") is not None else "0"
            prices.append(item)
        errors: Dict[int, str] = {}
        for start in range(0, len(prices), 1000):
            body = aa._post("/v1/product/import/prices", {"prices": prices[start:start + 1000]})
            for result in body.get("result") or []:
                if not result.get("updated"):
                    messages = "; ".join(str(e.get("message") or e.get("code")) for e in result.get("errors") or [])
                    errors[int(result.get("product_id") or 0)] = messages or "Ozon не применил минимальную цену"
        return errors

    return send(entries, with_prices=True)


@locked_costs
def run(repo_root: Path) -> None:
    """
    Отправляет в Ozon минимальные цены из costs.xlsx так, чтобы Ozon не добавлял товар в акции дешевле:
    1. «Минимальная цена продажи» → поле min_price товара. Ozon не принимает минимальную цену выше цены продажи,
       поэтому у товаров, чья цена уже ниже нашей минимальной, отправляется текущая цена — хотя бы её Ozon
       не опустит (о таких товарах — отдельный список: им нужно поднять цену).
    2. В том же запросе min_price_for_auto_actions_enabled = true — «Учитывать минимальную цену при автодобавлении
       в акции». Без этого флага минимальная цена при автодобавлении не работает.
    3. /v1/product/action/timer/update — учёт действует 30 дней с момента продления; продлеваем сразу.
    4. Перечитываем Ozon и проверяем по факту: минимальная цена та, что отправили, учёт включён.
    """
    import time

    costs_path = repo_root / COSTS_FILENAME
    print("📊 Минимальные цены из costs.xlsx...")
    df, key_col = load_costs_df(costs_path)
    wanted: Dict[str, int] = {}
    for _, row in df.iterrows():
        art = _artikul_normalize(row.get(key_col))
        try:
            value = float(row.get(COL_MIN_PRICE))
        except (TypeError, ValueError):
            continue
        if art and value > 0 and not pd.isna(value):
            wanted[_normalize_offer_id(art)] = int(round(value))
    if not wanted:
        print("⚠️ В costs.xlsx нет минимальных цен — сначала откройте «Цены и скидки» или нажмите «Рассчитать цены».")
        return

    print("📡 Текущие цены и учёт минимальной цены в Ozon...")
    rows = aa.build_rows(aa.load_prices(), {}, [])
    by_offer = {row["offer_id"]: row for row in rows}
    rows_by_pid = {row["product_id"]: row for row in rows}
    entries, capped, missing = [], [], []
    for offer_id, target in sorted(wanted.items(), key=lambda kv: (len(kv[0]), kv[0])):
        row = by_offer.get(offer_id)
        if not row:
            missing.append(offer_id)
            continue
        price = row.get("price")
        sent = target
        if price and target > price:
            sent = int(price)  # Ozon: «MinPrice must be less or equals than Price»
            capped.append((offer_id, target, sent))
        entries.append({"offer_id": offer_id, "product_id": row["product_id"], "min_price": str(sent),
                        "min_price_for_auto_actions_enabled": True})
    if missing:
        print(f"⚠️ Нет в Ozon: {len(missing)} артикулов ({', '.join(missing[:8])}{'…' if len(missing) > 8 else ''}) — пропущены.")
    if not entries:
        print("❌ Нечего отправлять.")
        return

    print(f"📤 Отправляю минимальные цены {len(entries)} товаров и включаю их учёт при автодобавлении в акции...")
    errors = _send_min_prices(entries, rows_by_pid)
    ok_ids = [e["product_id"] for e in entries if e["product_id"] not in errors]
    if ok_ids:
        print("⏱ Продлеваю учёт минимальной цены на 30 дней...")
        for start in range(0, len(ok_ids), 100):
            aa._post("/v1/product/action/timer/update", {"product_ids": [str(pid) for pid in ok_ids[start:start + 100]]})

    time.sleep(2)  # Ozon применяет изменения не мгновенно
    print("🔎 Проверяю по данным Ozon...")
    after = {row["product_id"]: row for row in aa.build_rows(aa.load_prices(), aa.load_timers(ok_ids), [])} if ok_ids else {}
    confirmed, not_applied = 0, []
    for entry in entries:
        pid = entry["product_id"]
        if pid in errors:
            continue
        row = after.get(pid) or {}
        if row.get("min_price") is not None and int(round(row["min_price"])) == int(entry["min_price"]) and row.get("min_price_on"):
            confirmed += 1
        else:
            not_applied.append(f"{entry['offer_id']}: в Ozon мин. цена {row.get('min_price')}, учёт {'включён' if row.get('min_price_on') else 'выключен'}")

    print(f"\n✅ Минимальная цена и её учёт в акциях действуют у {confirmed} из {len(entries)} товаров (проверено по данным Ozon).")
    expires = sorted(r["expires_at"] for pid, r in after.items() if r.get("expires_at") and pid in ok_ids)
    if expires:
        print(f"   Учёт действует до {expires[0][:10]} — продлите до этой даты (кнопка ещё раз или «Акции» → «Автодобавление»).")
    if capped:
        print(f"\n⚠️ У {len(capped)} товаров цена на Ozon ниже вашей минимальной — Ozon не принимает минимальную цену выше цены,")
        print("   поэтому в Ozon записана текущая цена: дешевле неё в акции не добавят. Чтобы защитить свою минимальную, поднимите цену:")
        for offer_id, target, sent in capped[:12]:
            print(f"   - {offer_id}: ваша минимальная {target} ₽, цена на Ozon {sent} ₽")
        if len(capped) > 12:
            print(f"   … и ещё {len(capped) - 12}")
    failed = [f"{rows_by_pid.get(pid, {}).get('offer_id', pid)}: {msg}" for pid, msg in errors.items()] + not_applied
    if failed:
        print(f"\n❌ Не применилось у {len(failed)} товаров:")
        for line in failed[:10]:
            print(f"   - {line}")
        raise RuntimeError(f"Минимальные цены: не применилось у {len(failed)} из {len(entries)} товаров.")


def main():
    repo_root = DATA_ROOT
    
    try:
        run(repo_root)
    except FileNotFoundError as e:
        print(f"Ошибка: {e}")
        sys.exit(1)
    except ValueError as e:
        print(f"Ошибка: {e}")
        sys.exit(1)
    except RuntimeError as e:
        print(f"Ошибка: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
