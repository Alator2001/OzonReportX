"""
Программа на демо-данных (сначала packaging/demo/make_demo.py) — для скриншотов README.

Открывается в браузере (http://127.0.0.1:8550). В Ozon и WB ничего не уходит: сеть отрезана, фоновые задачи
только пишут в журнал, а разделы, которые берут данные из кабинета вживую («Цены и скидки» → предельная цена,
заявки на скидку, «Остатки»), получают выдуманные ответы.

    .venv/bin/python packaging/demo/run_demo.py [--port 8550] [--native]
"""
from __future__ import annotations

import argparse
import os
import sys
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DEMO = Path(os.environ.get("OZONREPORTX_DEMO_DIR") or Path(__file__).resolve().parent / "data")
if not (DEMO / "costs.xlsx").exists():
    raise SystemExit(f"Нет демо-данных в {DEMO}. Сначала: .venv/bin/python packaging/demo/make_demo.py")
os.environ["OZONREPORTX_HOME"] = str(DEMO)
os.environ["HTTPS_PROXY"] = os.environ["HTTP_PROXY"] = "http://127.0.0.1:9"
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))

import flet as ft  # noqa: E402

import app_flet  # noqa: E402
from scripts import auto_actions, limit_price, stock_overview  # noqa: E402

TODAY = date.today()


def fake_stream_process(cmd, on_line, *args, **kwargs):
    on_line("Демо-режим: задача не запускается, в Ozon и WB ничего не отправляется.")
    return 0, ""


def fake_board(_root):
    """Акции декабря: два бустинга, эластичный и распродажа 12.12 с разными порогами по товарам."""
    soon = (TODAY + timedelta(days=4)).isoformat() + "T21:00:00Z"
    past = (TODAY - timedelta(days=20)).isoformat() + "T21:00:00Z"
    actions = [
        {"id": 1, "name": "Новогодний бустинг", "action_type": "STOCK_DISCOUNT", "fixed_boost": 55.0, "date_start": past},
        {"id": 2, "name": "Эластичный бустинг", "action_type": "ELASTIC_BOOSTING", "fixed_boost": None, "date_start": past},
        {"id": 3, "name": "Распродажа 12.12", "action_type": "STOCK_DISCOUNT", "fixed_boost": 30.0, "date_start": past},
        {"id": 4, "name": "Новогодний супербустинг", "action_type": "STOCK_DISCOUNT", "fixed_boost": 65.0, "date_start": soon},
    ]
    from recommended_prices import load_costs_df

    df, key_col, _ = load_costs_df(DEMO / "costs.xlsx")
    rows = df.set_index(df[key_col].astype(str))
    limits, pid_to_offer, loaded = {}, {}, {a["id"]: ([], []) for a in actions}
    for pid, (offer_id, row) in enumerate(rows.iterrows(), start=100):
        low, high = float(row["Минимальная цена продажи"]), float(row["Желательная цена продажи"])
        price = float(row["Текущая цена на Ozon"])
        limits[offer_id], pid_to_offer[pid] = (low, high), offer_id
        base = {"id": pid, "price": price, "min_seller_price": round(low * 0.93), "add_mode": "SELLER"}
        loaded[1][0].append({**base, "action_price": round(price * 0.95), "max_action_price": round(low * 1.04)})
        loaded[2][0].append({**base, "action_price": price, "max_action_price": round(high * 0.8),
                             "price_min_elastic": round(high * 0.8), "price_max_elastic": round(low * 1.02),
                             "min_boost": 15, "max_boost": 55})
        loaded[3][1].append({**base, "action_price": 0, "max_action_price": round(low * 0.97)})
        loaded[4][1].append({**base, "action_price": 0, "max_action_price": round(low * 1.01)})
    context = {"limits": limits, "pid_to_offer": pid_to_offer, "actions": actions}
    economics, note = limit_price.load_economics(DEMO)
    articles = limit_price.build_board(context, loaded, TODAY.isoformat(), economics)
    return {"ok": True, "loaded": f"{TODAY.isoformat()}T12:00:00", "articles": articles, "economics_note": note,
            "message": f"Артикулов с доступными акциями: {len(articles)}."}


def fake_discount_plan(_root):
    items = []
    for n, (offer_id, requested, minimum) in enumerate((("2105", 2190, 2051), ("2101", 1120, 1172), ("2110", 640, 603)), 1):
        ok = requested >= minimum
        reason = (f"Запрошенная цена {requested:.2f} ₽ {'не ниже' if ok else 'ниже'} минимальной цены {minimum:.2f} ₽.")
        approve = {"id": str(n), "approved_price": requested, "approved_quantity_min": 1, "approved_quantity_max": 2,
                   "seller_comment": reason}
        items.append({"id": str(n), "sku": f"98765432{n}", "offer_id": offer_id, "requested_price": float(requested),
                      "requested_quantity_min": 1, "requested_quantity_max": 2, "min_price": float(minimum),
                      "price_state": "ok" if ok else "below_min", "price_delta": float(requested - minimum),
                      "recommended_action": "approve" if ok else "decline", "recommendation_reason": reason,
                      "approve_payload": approve, "decline_payload": {"id": str(n), "seller_comment": reason}})
    return {"ok": True, "message": f"Найдено {len(items)} новых заявок на скидку.", "items": items,
            "approve_tasks": [i["approve_payload"] for i in items if i["recommended_action"] == "approve"],
            "decline_tasks": [i["decline_payload"] for i in items if i["recommended_action"] == "decline"]}


def fake_calendar(_root):
    """Те же четыре акции, что и у ползунков, — на шкале календаря."""
    from datetime import datetime
    day = lambda n: (TODAY + timedelta(days=n)).isoformat()
    offers = [f"21{n:02d}" for n in range(1, 13)]
    members = lambda ids, cut: [{"offer_id": o, "price": 1000.0, "action_price": round(1000 * (1 - cut)), "discount": cut,
                                 "boost": 15.0} for o in ids]
    actions = [
        {"id": "1", "name": "Новогодний бустинг", "type": "STOCK_DISCOUNT", "fixed_boost": 55.0, "start": day(-20), "end": day(18),
         "auto_add_dates": [day(3)], "freeze_date": None, "can_add": 4, "participating": 8, "error": None,
         "participants": members(offers[:8], 0.05)},
        {"id": "2", "name": "Эластичный бустинг", "type": "ELASTIC_BOOSTING", "fixed_boost": None, "start": day(-20), "end": day(40),
         "auto_add_dates": [], "freeze_date": None, "can_add": 0, "participating": 12, "error": None,
         "participants": members(offers, 0.0)},
        {"id": "3", "name": "Распродажа 12.12", "type": "STOCK_DISCOUNT", "fixed_boost": 30.0, "start": day(-1), "end": day(1),
         "auto_add_dates": [], "freeze_date": None, "can_add": 12, "participating": 0, "error": None, "participants": []},
        {"id": "4", "name": "Новогодний супербустинг", "type": "STOCK_DISCOUNT", "fixed_boost": 65.0, "start": day(4), "end": day(24),
         "auto_add_dates": [day(2)], "freeze_date": None, "can_add": 12, "participating": 0, "error": None, "participants": []},
    ]
    return {"loaded": datetime.now().isoformat(timespec="seconds"), "actions": actions}


def fake_auto_state(_root):
    from datetime import datetime, timezone
    from recommended_prices import load_costs_df

    df, key_col, _ = load_costs_df(DEMO / "costs.xlsx")
    now = datetime.now(timezone.utc)
    rows = []
    for n, (_i, row) in enumerate(df.iterrows()):
        offer = str(row[key_col]).split(".")[0]
        on = n % 4 != 3
        hours = 40.0 if n == 1 else 24 * (12 + n)
        rows.append({"product_id": 100 + n, "offer_id": offer, "price": float(row["Текущая цена на Ozon"]), "old_price": None,
                     "min_price": float(row["Минимальная цена продажи"]), "auto_add": n % 3 == 0, "min_price_on": on,
                     "expires_at": (now + timedelta(hours=hours)).isoformat() if on else None,
                     "hours_left": hours if on else None, "auto_add_changed_at": None, "reverted_by_ozon": False})
    return {"loaded": datetime.now().isoformat(timespec="seconds"), "rows": rows}


def fake_ozon_stock(root, today):
    stock = {"2101": 64, "2102": 18, "2103": 120, "2104": 9, "2105": 11, "2106": 26, "2107": 0, "2108": 37,
             "2109": 52, "2110": 70, "2111": 14, "2112": 140}
    need = {"2101": 80, "2102": 45, "2103": 95, "2104": 110, "2105": 20, "2106": 30, "2107": 34, "2108": 40,
            "2109": 50, "2110": 60, "2111": 25, "2112": 90}
    return {"needs": {a: {"need_fbo": need[a], "fbs_demand": round(need[a] * 0.3, 1)} for a in need},
            "own": {a: max(0, need[a] // 3 - 4) for a in need}, "stock": stock,
            "transit": {"2104": 60, "2107": 30, "2102": 20}, "level": 0.9,
            "note": "Ozon: прогноз на 30 дней — 679 шт. (за прошлые 30 дней продано 641), с поправкой на сезон"}


def fake_wb_stock(root, today):
    stock = {"2101": 30, "2102": 12, "2103": 44, "2104": 5, "2106": 9, "2108": 21, "2109": 18, "2110": 33, "2112": 60}
    need = {"2101": 35, "2102": 20, "2103": 40, "2104": 45, "2106": 12, "2108": 18, "2109": 22, "2110": 28, "2112": 50}
    return {"needs": {a: {"need_fbw": need[a], "fbs_demand": round(need[a] * 0.25, 1)} for a in need},
            "own": {a: max(0, need[a] // 4 - 2) for a in need}, "stock": stock, "transit": {"2104": 30},
            "level": 0.9, "note": "WB: прогноз на 30 дней — 270 шт. (за прошлые 30 дней продано 248)"}


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, default=8550)
    parser.add_argument("--native", action="store_true", help="Окно программы вместо браузера")
    args = parser.parse_args()
    app_flet.stream_process = fake_stream_process
    app_flet.build_discount_request_plan = fake_discount_plan
    app_flet.process_discount_request_item = lambda item, action: {"ok": True, "message": "Демо: заявка обработана."}
    app_flet.process_discount_request_plan = lambda plan: {"ok": True, "message": "Демо: заявки обработаны."}
    limit_price.load_board = fake_board
    app_flet.load_actions_calendar = fake_calendar
    auto_actions.load_state = fake_auto_state
    stock_overview.load_ozon = fake_ozon_stock
    stock_overview.load_wb = fake_wb_stock
    if args.native:
        ft.run(app_flet.main)
    else:
        import webbrowser
        if os.environ.get("OZONREPORTX_DEMO_NO_BROWSER"):
            webbrowser.open = lambda *a, **k: True  # открывает внешний инструмент (превью), а не системный браузер
        ft.run(app_flet.main, view=ft.AppView.WEB_BROWSER, port=args.port)


if __name__ == "__main__":
    main()
