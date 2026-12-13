"""Минимальные цены в Ozon: флаг учёта в автоакциях, потолок по цене продажи, продление таймера, проверка по факту."""
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
import update_prices as up  # noqa: E402


class MinPriceUploadTests(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.TemporaryDirectory()
        self.addCleanup(self.dir.cleanup)
        self.frame = pd.DataFrame({"Артикул": [1101.0, 1102.0, 9999.0], up.COL_MIN_PRICE: [1000, 1500, 700]})
        self.ozon = {7: {"price": "1290", "min_price": "800"}, 8: {"price": "1239", "min_price": "900"}}
        self.calls = []

    def prices(self):
        return [{"product_id": pid, "offer_id": offer, "price": {"price": p["price"], "old_price": "0", "min_price": p["min_price"]}}
                for (pid, p), offer in zip(self.ozon.items(), ("1101", "1102"))]

    def post(self, path, payload, attempts=3):
        self.calls.append((path, payload))
        if path == "/v1/product/import/prices":
            for entry in payload["prices"]:
                self.ozon[entry["product_id"]]["min_price"] = entry["min_price"]
            return {"result": [{"product_id": e["product_id"], "offer_id": e["offer_id"], "updated": True} for e in payload["prices"]]}
        if path == "/v1/product/action/timer/status":
            return {"statuses": [{"product_id": pid, "min_price_for_auto_actions_enabled": True, "expired_at": "2027-01-12T00:00:00Z"}
                                 for pid in payload["product_ids"]]}
        return {}

    def run_upload(self):
        with patch.object(up, "load_costs_df", return_value=(self.frame, "Артикул")), \
                patch.object(up.aa, "load_prices", side_effect=self.prices), \
                patch.object(up.aa, "_post", side_effect=self.post), patch("time.sleep"):
            up.run(Path(self.dir.name))

    def test_sends_min_price_with_auto_action_flag_and_extends_timer(self):
        self.run_upload()
        sent = next(p for path, p in self.calls if path == "/v1/product/import/prices")["prices"]
        self.assertEqual([(e["offer_id"], e["min_price"]) for e in sent], [("1101", "1000"), ("1102", "1239")])
        self.assertTrue(all(e["min_price_for_auto_actions_enabled"] is True for e in sent))
        # Цена в запросе — та же, что в Ozon сейчас: без неё Ozon отклоняет минимальную цену.
        self.assertEqual([(e["price"], e["old_price"]) for e in sent], [("1290", "0"), ("1239", "0")])
        timer = next(p for path, p in self.calls if path == "/v1/product/action/timer/update")
        self.assertEqual(sorted(timer["product_ids"]), ["7", "8"])

    def test_min_price_above_price_is_capped_at_price(self):
        # 1102: наша минимальная 1500 ₽ выше цены 1239 ₽ — Ozon такое не примет, записываем 1239 ₽.
        self.run_upload()
        self.assertEqual(self.ozon[8]["min_price"], "1239")

    def test_not_applied_in_ozon_is_an_error(self):
        def lazy_post(path, payload, attempts=3):
            if path == "/v1/product/import/prices":
                self.calls.append((path, payload))
                return {"result": [{"product_id": e["product_id"], "updated": True} for e in payload["prices"]]}  # но не записал
            return self.post(path, payload, attempts)
        with patch.object(up, "load_costs_df", return_value=(self.frame, "Артикул")), \
                patch.object(up.aa, "load_prices", side_effect=self.prices), \
                patch.object(up.aa, "_post", side_effect=lazy_post), patch("time.sleep"):
            with self.assertRaises(RuntimeError):
                up.run(Path(self.dir.name))


if __name__ == "__main__":
    unittest.main()
