"""WB Returns and Item Movement Report.

This is a logistics report (why an item was returned and where it currently is on
its way back), not a financial one — it carries no monetary amount. Source:
dev.wildberries.ru/docs/openapi/reports#tag/returnsAndItemMovementReport (GET /api/analytics/v1/item-returns,
заменил /api/v1/analytics/goods-return, отключённый WB 26.10.2026).
"""
from collections import Counter
from datetime import date, datetime, timedelta
import threading
import time

import requests

BASE = "https://seller-analytics-api.wildberries.ru/api/analytics/v1/item-returns"
MAX_LOOKBACK_DAYS = 31
STATUSES = ("active", "archive")
PAGE_LIMIT = 1000
REQUEST_PAUSE = 2.0  # лимит WB — запрос в минуту с запасом 10 подряд; при 429 ждём по заголовкам
_request_lock = threading.Lock()
_next_request = 0.0


class ReturnsError(RuntimeError):
    pass


class ReturnsClient:
    def __init__(self, token, cancel=None, progress=lambda message: None, session=None):
        if not token:
            raise ReturnsError("Добавьте API-токен WB с доступом к категории «Аналитика» в настройках.")
        self.token, self.cancel, self.progress = token, cancel or threading.Event(), progress
        self.session = session or requests.Session()

    def check_cancel(self):
        if self.cancel.is_set():
            raise ReturnsError("Загрузка отчёта о возвратах WB отменена.")

    def request(self, params):
        """Одна страница отчёта. 204 — возвратов за период нет."""
        global _next_request
        while not _request_lock.acquire(timeout=0.2):
            self.check_cancel()
        try:
            for _attempt in range(3):
                self.check_cancel()
                while time.monotonic() < _next_request:
                    self.cancel.wait(min(0.25, _next_request - time.monotonic()))
                    self.check_cancel()
                _next_request = time.monotonic() + REQUEST_PAUSE
                self.progress("Загрузка отчёта о возвратах WB…")
                try:
                    response = self.session.get(BASE, params=params, headers={"Authorization": self.token},
                                                timeout=(10, 60))
                except requests.RequestException:
                    raise ReturnsError("Не удалось связаться с WB. Проверьте соединение и повторите загрузку.") from None
                if response.status_code == 204:
                    return []
                if response.status_code == 429:
                    delays = [60.0]
                    for key in ("X-Ratelimit-Retry", "X-Ratelimit-Reset", "Retry-After"):
                        try:
                            delay = float(response.headers.get(key, 0))
                            if 0 <= delay < float("inf"):
                                delays.append(delay)
                        except (ValueError, TypeError):
                            pass
                    _next_request = time.monotonic() + max(delays)
                    continue
                if response.status_code != 200:
                    message = {401: "Токен WB недействителен или истёк.",
                               403: "У токена WB нет доступа к категории «Аналитика» (отчёт о возвратах)."}.get(
                                   response.status_code, f"WB вернул HTTP {response.status_code}. Возвраты не обновлены.")
                    raise ReturnsError(message)
                try:
                    payload = response.json()
                except ValueError:
                    raise ReturnsError("WB вернул некорректный JSON.") from None
                records = payload.get("report") if isinstance(payload, dict) else None
                if not isinstance(records, list) or any(not isinstance(row, dict) for row in records):
                    raise ReturnsError("Некорректный формат отчёта о возвратах WB.")
                return records
            raise ReturnsError("WB ограничил запросы отчёта о возвратах. Повторите позже.")
        finally:
            _request_lock.release()

    def fetch(self, days=MAX_LOOKBACK_DAYS):
        """Активные и архивные возвраты за последние days дней (WB отдаёт их только раздельно)."""
        days = min(days, MAX_LOOKBACK_DAYS)
        date_to = date.today()
        date_from = date_to - timedelta(days=days)
        records = []
        for status in STATUSES:
            offset = 0
            while True:
                page = self.request({"dateFrom": date_from.isoformat(), "dateTo": date_to.isoformat(),
                                     "status": status, "limit": PAGE_LIMIT, "offset": offset})
                records.extend(_normalize(row) for row in page)
                if len(page) < PAGE_LIMIT:
                    break
                offset += PAGE_LIMIT
        self.check_cancel()
        return {"version": 1, "fetched_at": datetime.now().isoformat(timespec="seconds"),
                "period_days": days, "records": records}


def _normalize(row):
    """В item-returns статус называется returnStatus, а отдельной причины нет: её роль играет тип возврата."""
    return {**row, "status": row.get("returnStatus"), "reason": row.get("reason") or row.get("returnType")}


def summarize(data):
    records = data.get("records", [])
    return {
        "total": len(records),
        "by_status": dict(Counter(str(row.get("status") or "не указан") for row in records)),
        "by_reason": dict(Counter(str(row.get("reason") or "не указана") for row in records)),
        "by_type": dict(Counter(str(row.get("returnType") or "не указан") for row in records)),
        "by_srid": {row["srid"]: row for row in records if row.get("srid")},
    }


def top(counter, limit=5):
    return sorted(counter.items(), key=lambda item: item[1], reverse=True)[:limit]
