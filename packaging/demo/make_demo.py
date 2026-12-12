"""
Демо-данные для скриншотов README: вымышленный магазин «Уютная кухня».

Создаёт отдельную папку данных (по умолчанию packaging/demo/data, в git не попадает) с costs.xlsx,
настройками маржи и месячными отчётами Ozon за несколько месяцев. Всё строится настоящим кодом программы
(Monthly_sales_report, price_management), но ответы Ozon подменяются выдуманными — сеть не нужна,
реальные ключи и данные не используются.

    .venv/bin/python packaging/demo/make_demo.py            # затем packaging/demo/run_demo.py
"""
from __future__ import annotations

import json
import os
import random
import shutil
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
DEMO = Path(os.environ.get("OZONREPORTX_DEMO_DIR") or Path(__file__).resolve().parent / "data")

# Модули программы читают папку данных при импорте — задаём её заранее. Сеть отрезаем: всё, что не подменено,
# падает сразу, а не уходит в настоящий Ozon.
os.environ["OZONREPORTX_HOME"] = str(DEMO)
os.environ["HTTPS_PROXY"] = os.environ["HTTP_PROXY"] = "http://127.0.0.1:9"
sys.path.insert(0, str(ROOT / "scripts"))

random.seed(42)

# Артикул, название, себестоимость, обычная цена, ставка комиссии Ozon, логистика ₽, продаж в месяц
PRODUCTS = [
    ("2101", "Доска разделочная из бука, 30 см", 260, 1290, 0.38, 165, 46),
    ("2102", "Доска разделочная из бука, 40 см", 340, 1690, 0.38, 190, 31),
    ("2103", "Набор деревянных лопаток, 5 шт.", 180, 890, 0.42, 120, 58),
    ("2104", "Подставка под горячее, пробка", 90, 490, 0.45, 95, 64),
    ("2105", "Хлебница бамбуковая с крышкой", 620, 2490, 0.32, 260, 14),
    ("2106", "Поднос сервировочный, дуб", 410, 1890, 0.36, 210, 19),
    ("2107", "Органайзер для специй, 12 баночек", 530, 2190, 0.34, 230, 22),
    ("2108", "Менажница из ясеня, 3 секции", 300, 1390, 0.40, 170, 27),
    ("2109", "Держатель для бумажных полотенец", 210, 990, 0.42, 150, 35),
    ("2110", "Набор подставок под кружки, 6 шт.", 120, 690, 0.45, 100, 41),
    ("2111", "Доска для сыра с ножом", 480, 1990, 0.36, 200, 17),
    ("2112", "Солонка деревянная с крышкой", 70, 450, 0.48, 90, 52),
]
MONTHS = [(2026, 7), (2026, 8), (2026, 9), (2026, 10), (2026, 11)]
SEASON = {7: 0.78, 8: 0.86, 9: 0.95, 10: 1.05, 11: 1.32}  # к Чёрной пятнице продажи растут


def write_settings() -> None:
    if DEMO.exists():
        shutil.rmtree(DEMO)
    DEMO.mkdir(parents=True)
    # Ключи-заглушки: разделы, которым нужен кабинет, открываются, но в Ozon ничего не уходит (сеть отрезана).
    (DEMO / ".env").write_text("OZON_CLIENT_ID=demo\nOZON_API_KEY=demo\nMARKETPLACE_SETUP_VERSION=1\n", encoding="utf-8")
    (DEMO / "margin_settings.json").write_text(json.dumps({"min_margin": 0.17, "desired_margin": 0.30}), encoding="utf-8")


def write_costs() -> None:
    import pandas as pd
    from file_io import write_costs_dataframe

    df = pd.DataFrame({"Артикул": [int(p[0]) for p in PRODUCTS], "Себестоимость": [p[2] for p in PRODUCTS]})
    write_costs_dataframe(df, DEMO / "costs.xlsx")


def month_orders(year: int, month: int):
    """Заказы месяца и начисления к ним в формате, который отдаёт Ozon после разбора (get_transactions_by_posting)."""
    first = date(year, month, 1)
    last = (first.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
    postings, finances, n = [], {}, 0
    for offer_id, name, _cost, price, commission, logistics, per_month in PRODUCTS:
        count = max(1, round(per_month * SEASON[month] * random.uniform(0.85, 1.15)))
        for _ in range(count):
            n += 1
            day = first + timedelta(days=random.randint(0, (last - first).days))
            schema = "FBO" if random.random() < 0.7 else "FBS"
            number = f"{random.randint(10000000, 99999999)}-{random.randint(1000, 9999)}-1"
            roll = random.random()
            status = "cancelled" if roll < 0.05 else "delivering" if (month == 11 and day.day > 26) else "delivered"
            sold = round(price * random.uniform(0.86, 1.0))  # часть заказов — по цене акции
            post = {"posting_number": number, "status": status, "__schema": schema,
                    "products": [{"offer_id": offer_id, "name": name, "quantity": 1, "price": str(sold)}]}
            post["in_process_at" if schema == "FBO" else "shipment_date"] = f"{day.isoformat()}T10:00:00Z"
            postings.append(post)
            if status == "cancelled":
                finances[number] = [{"amount": Decimal(-round(logistics * 0.3)), "sale_commission": Decimal(0),
                                     "accruals_for_sale": Decimal(0), "is_return": False, "has_commission_data": False}]
                continue
            fee = Decimal(round(sold * commission * random.uniform(0.95, 1.05), 2))
            ship = Decimal(round(logistics * random.uniform(0.85, 1.2), 2))
            returned = status == "delivered" and random.random() < 0.04
            finances[number] = [{"amount": Decimal(sold) - fee - ship, "sale_commission": -fee,
                                 "accruals_for_sale": Decimal(sold), "is_return": False, "has_commission_data": True}]
            if returned:
                finances[number].append({"amount": -(Decimal(sold) - fee) - Decimal(90), "sale_commission": fee,
                                         "accruals_for_sale": Decimal(-sold), "is_return": True, "has_commission_data": True})
    return postings, finances


def write_reports() -> None:
    import Monthly_sales_report as report
    from report_paths import ozon_report_path

    months_ru = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                 "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
    report.get_monthly_balance_reports = lambda month, year: []
    report.get_star_products_for_month = lambda month, year, reports=None: 0.0
    report.get_product_placement_in_ozon_warehouses_for_month = lambda month, year, reports=None: 3200.0 + month * 410
    balance = {"value": 41250.0}
    for year, month in MONTHS:
        postings, finances = month_orders(year, month)
        accrued = float(sum(t["amount"] for items in finances.values() for t in items)) - 1850
        opening = balance["value"]
        paid = round(accrued * 0.93 / 100) * 100
        balance["value"] = round(opening + accrued - paid, 2)
        report.summarize_balance_month = (lambda m, y, reports=None, _o=opening, _a=accrued, _p=paid: {
            "opening_balance": _o, "closing_balance": round(_o + _a - _p, 2), "accrued": round(_a, 2), "payments": -_p,
            "sales_fee": 0.0, "returns_fee": 0.0, "services": {}, "early_payment_fee": 0.0})
        spend = round(9000 * SEASON[month])
        report.get_campaigns_data_for_excel = lambda session, date_from, date_to, _s=spend: [
            {"ID кампании": 1100 + i, "Название кампании": name, "Состояние": "CAMPAIGN_STATE_RUNNING",
             "Тип оплаты": "CPC", "Тип объекта": "SKU", "Расход за период (руб.)": round(_s * share, 2),
             "Показы": round(_s * share * 31), "Клики": round(_s * share / 9.5), "CTR (%)": 3.1,
             "Средняя цена клика (руб.)": 9.5, "Заказы (шт.)": round(_s * share / 95),
             "Заказы (руб.)": round(_s * share * 8.4, 2), "ДРР (%)": round(100 / 8.4, 2)}
            for i, (name, share) in enumerate((("Доски разделочные — поиск", 0.55), ("Кухонные аксессуары", 0.30),
                                                ("Хлебницы и подносы", 0.15)))]

        def fake_transactions(date_from, date_to, session=None, account_charges=None, _f=finances, _m=month):
            if account_charges is not None:
                account_charges.append({"date": f"{year}-{_m:02d}-05", "type_id": 77, "unit_number": "",
                                        "amount": Decimal(-1850)})
            return _f

        report.get_transactions_by_posting = fake_transactions
        date_from, date_to = report.date_range_for_month(month, year)
        output = str(ozon_report_path(DEMO, year, month, create=True))
        report.to_excel(postings, date_from, date_to, month, year, output_file=output, session=object())
        report.calc_business_indicators(output, session=object(), date_from=date_from, date_to=date_to,
                                        ozon_promotion_cost_override=spend,
                                        external_marketing_cost_override=0)
        report.apply_report_design(output, title=f"{months_ru[month - 1]} {year}")
        print(f"✅ {months_ru[month - 1]} {year}: заказов {len(postings)}")


def write_pricing() -> None:
    import price_management as pm
    import recommended_prices as rp

    rates = {p[0]: p[4] for p in PRODUCTS}
    rp.get_sales_commission_rates = lambda offer_ids: {o: rates[o] for o in offer_ids if o in rates}
    # Текущие цены: у части товаров цена ниже минимальной — так видна подсветка.
    current = {"2101": 1390, "2102": 1650, "2103": 1090, "2104": 690, "2105": 2290, "2106": 1990,
               "2107": 2190, "2108": 1290, "2109": 1190, "2110": 790, "2111": 1890, "2112": 590}
    promo = {"2104": 640, "2108": 1190, "2112": 560}
    fake_prices = lambda offer_ids: ({o: float(current[o]) for o in offer_ids if o in current},
                                     {o: float(promo.get(o, current[o])) for o in offer_ids if o in current})
    pm.get_product_prices_from_ozon = fake_prices
    pm.action_calculate_optimal_prices(DEMO)
    pm.action_get_current_prices(DEMO)


def write_abc() -> None:
    import ABC_XYZ_analytics_report as abc

    cwd = os.getcwd()
    os.chdir(DEMO)  # --output_dir относительно папки данных, как при запуске из программы
    try:
        abc.main(["-i", str(DEMO / "reports" / "Ozon"), "--output_dir", "ABC&XYZ reports", "--from-month", "7",
                  "--from-year", "2026", "--to-month", "11", "--to-year", "2026"])
    finally:
        os.chdir(cwd)


def main() -> None:
    from utils import set_prompt_force

    set_prompt_force(True)
    write_settings()
    write_costs()
    write_reports()
    write_pricing()
    write_abc()
    print(f"Готово: {DEMO}")


if __name__ == "__main__":
    main()
