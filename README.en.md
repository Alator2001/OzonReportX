<div align="center">

<img src="img/ozonreportx-icon.png" width="112" alt="OzonReportX">

# OzonReportX

**A free desktop app for Ozon and Wildberries sellers: profit, prices, promotions and stock — in one window on your own computer.**

[![Latest release](https://img.shields.io/github/v/release/Alator2001/OzonReportX?label=version)](https://github.com/Alator2001/OzonReportX/releases/latest)
[![Downloads](https://img.shields.io/github/downloads/Alator2001/OzonReportX/total?label=downloads)](https://github.com/Alator2001/OzonReportX/releases)
[![License GPL-3.0](https://img.shields.io/github/license/Alator2001/OzonReportX?label=license)](LICENSE)
![Windows and macOS](https://img.shields.io/badge/Windows%20%7C%20macOS-ready%20to%20run-0E6B5C)

### [⬇️ Download for Windows and macOS](https://github.com/Alator2001/OzonReportX/releases/latest)

No Python needed · your data never leaves your computer · open source

[Русский](README.md) · **English** · [中文](README.zh-CN.md)

</div>

<p align="center"><img src="img/screens/dashboard.jpg" alt="Business summary: revenue, net profit, margin, Ozon costs and payouts for the month" width="900"></p>

OzonReportX pulls data from your Ozon (and Wildberries) seller account through the official API, calculates **net profit
for every order**, **unit economics** and **prices**, and tells you what to change. Everything runs locally: API keys and
reports stay on your machine, and nothing is sent to Ozon without your confirmation.

- 💸 **What you actually earned** — revenue minus commission, logistics, ads, storage and cost of goods, per order and per month.
- ✅ **Has Ozon paid you in full** — payout reconciliation shows which months Ozon has settled and how much is still owed.
- 🏷️ **Promotions without losses** — for every product you see which promotions it lands in at a given price and what you earn.
- 📦 **How much to ship and keep** — stock and demand across Ozon and WB warehouses and your own.
- 🔒 **Free, no cloud** — you never hand your seller-account keys to a third-party service.

> The app's interface is in Russian (it is built for sellers on Russian marketplaces). Button names below are given
> in Russian in quotes so you can find them. Screenshots use a made-up demo store — data from [`packaging/demo`](packaging/demo).

## Contents

- [What's inside](#whats-inside)
- [Install in 3 steps](#install-in-3-steps)
- [Connecting your accounts](#connecting-your-accounts)
- [Cost of goods: costs.xlsx](#cost-of-goods-costsxlsx)
- [Sections in detail](#sections-in-detail)
- [Files, updates, moving to another computer](#files-updates-moving-to-another-computer)
- [FAQ](#faq)
- [Security](#security)
- [For developers](#for-developers)

## What's inside

### 📊 Business summary and Excel report
Revenue, net profit, margin, every Ozon cost and payout for the month. Each month is saved as an Excel file: a readable
summary sheet first, then every order, ads and non-order charges. Profit and turnover charts across months.

<p align="center"><img src="img/screens/excel.jpg" alt="Summary sheet of the monthly Excel report" width="820"></p>

### 💰 Prices and discounts
Minimum and target price for every product, based on your margin and **Ozon's current commission for that product**.
Prices below the minimum are highlighted in red. Customer discount requests come with an approve / decline suggestion.

<p align="center"><img src="img/screens/prices.jpg" alt="Prices: discount requests and the price table with profitability" width="900"></p>

### 🏷️ Promotions and the limit price
Since October 2026 a single limit price decides participation in all Ozon promotions. Drag the slider and you instantly
see which promotions the product joins, what boost it gets and the profit per sale. **«Подобрать баланс»** (find balance)
picks the price that maximizes profit over the period.

<p align="center"><img src="img/screens/promo.jpg" alt="Limit price: a slider per product with promotion thresholds" width="900"></p>

### 🏬 Stock and supply planning
One table for Ozon and Wildberries: units in your own warehouse, in Ozon (FBO) and WB (FBW) warehouses, and how many you
need for the next 30 days. The FBO supply plan is split by warehouse and accounts for seasonality.

<p align="center"><img src="img/screens/stocks.jpg" alt="Ozon and WB stock and how much to keep" width="900"></p>

### 🧮 ABC/XYZ analysis
Which products bring the profit (A/B/C) and how stable their demand is (X/Y/Z). The matrix shows what to always keep
in stock and what is a candidate for removal.

<p align="center"><img src="img/screens/abc.jpg" alt="ABC × XYZ matrix" width="900"></p>

### And more
| | |
|---|---|
| 📣 **Ads** | Cost-per-click bids from product economics: how much you can pay per click and still be profitable |
| 🔎 **Analysis** | Why a product sells (or doesn't) without ads: availability, price, price index, listing, funnel, seasonality |
| 🔍 **Search** | Which queries bring buyers to your products and which words your listings are missing; positions by region |
| 🤖 **AI assistant** | Ask about your store in plain words — a local model via Ollama, your data stays on your computer |
| 🟣 **Wildberries** | Business summary, payout reconciliation, prices, promotions and stock plan for WB |

## Install in 3 steps

1. **Download the archive** from the [latest release](https://github.com/Alator2001/OzonReportX/releases/latest):

   | System | File |
   |---|---|
   | Windows 10/11 | `OzonReportX-…-Windows.zip` |
   | Mac with Apple M1–M4 | `OzonReportX-…-macOS-arm64.zip` |
   | Intel Mac | `OzonReportX-…-macOS-x86_64.zip` |

2. **Run it.** Windows — unzip and open `OzonReportX.exe` (if you see "Windows protected your PC", click "More info" →
   "Run anyway"). macOS — move `OzonReportX.app` to Applications and, the first time, right-click → Open
   (the app is not signed with an Apple certificate).
3. **Connect your account and fill in the cost of goods** — the setup wizard opens by itself. Then open
   «Бизнес-сводка» (Business summary), pick a month and click **«Сформировать отчёт»** (Generate report).

Your data (reports, `costs.xlsx`, keys, settings) lives in **Documents/OzonReportX** and survives updates. You can choose
another folder in «Настройки» (Settings) → «Папка с данными» (Data folder).

<details>
<summary><b>Running from source (Python)</b></summary>

1. Install **Python 3.14** from [python.org](https://www.python.org/downloads/) (on Windows tick "Add python.exe to PATH";
   on macOS `brew install python@3.14` works too).
2. Download the code as an archive or with `git clone`.
3. Run `OzonReportX_UI.bat` (Windows) or `OzonReportX_UI.command` (macOS). On first start the app creates its own
   environment and installs libraries — this takes a few minutes.

On macOS, if a `.command` file says it has no permission to run, run `chmod +x *.command` in the app folder.
If your Documents folder syncs with iCloud, turn off "Optimize Mac Storage" for the app folder.
</details>

## Connecting your accounts

The wizard opens on first start; later — «Настройки» → «Настроить подключения» (Settings → Set up connections).
You can connect one marketplace now and the rest later.

| What | Where to get it | What for |
|---|---|---|
| **Ozon Client ID and API key** | Ozon seller account → [Settings → API keys](https://seller.ozon.ru/app/settings/api-keys), role **Admin** | Everything Ozon-related. The key is shown only once — save it right away |
| **Ozon Performance Client ID and Secret** *(optional)* | Ozon seller account → Promotion → API | Ad spend in the report, the Ads section |
| **Wildberries API token** *(optional)* | WB seller account → API integrations → Create token → Manual integration | Wildberries sections. Read-only is enough; categories: Finance, Prices and discounts, Analytics, Statistics, Content, Marketplace |

> **Why Admin:** besides reading data, the app changes prices, promotion participation and discount requests when you
> tell it to, and Ozon's narrower roles don't cover every method it needs.
> **Ozon keys expire.** If you see "Api-key has expired", create a new key and paste it into Settings.

Keys are stored in the `.env` file in your data folder and are never sent anywhere else.

## Cost of goods: costs.xlsx

Your product list — without it the app can't calculate profit or prices. It needs a sheet named **«Основной»** with two columns:

| Артикул (SKU) | Себестоимость (unit cost) |
|---|---|
| 2101 | 260 |
| 2102 | 340 |

**Артикул** is your Ozon SKU (`offer_id`), **Себестоимость** is what one unit costs you, in rubles. The app fills in
the remaining columns itself. You can edit costs right in the app: «Цены и скидки» (Prices) → the table → «Сохранить
изменения» (Save changes).

## Sections in detail

<details>
<summary><b>📊 Business summary</b></summary>

Pick a month → **«Сформировать отчёт»**. The app loads FBS and FBO orders, Ozon accruals, ads and storage and saves the
report to `reports/Ozon/<Year>/<Month> <Year>.xlsx`.

- Loading takes a few minutes: Ozon rate-limits its API.
- Ozon posts accruals with a delay. The app collects them up to 21 days after month end; orders without an accrual are
  marked "awaiting settlement" and are not counted in profit. Rebuild last month's report 2–3 weeks later for exact numbers.
- **Payout reconciliation:** Ozon payouts close months in order, oldest first — cost of goods first, then profit.
  It needs reports for every month since the store started.
- **«Построить»** (Build) draws a profit, turnover or margin chart; missing months are generated automatically.
</details>

<details>
<summary><b>💰 Prices and discounts</b></summary>

- Set the **minimum** and **target margin** (e.g. 0.17 and 0.30) and save. When you open the section the app recalculates
  minimum and target prices and pulls current prices from Ozon (at most every 5 minutes).
- Commission is Ozon's current rate for each product (including the boost surcharge if the product is in a boost
  promotion); logistics comes from last month's report.
- **«Мин. цены в Ozon»** sends minimum prices to Ozon and turns on their use in promotions for 30 days, so Ozon
  won't add a product to a promotion below it. Press it again after 30 days — Ozon switches this off on its own.
- **Discount requests** load when you open the section. The app suggests approving a request if the price is not below
  your minimum. «Обработать автоматически» (Process automatically) approves recommended requests and **declines** the rest.

Prices in the app are **seller prices** — Ozon calculates commission and payouts from them. Buyers see the price after
Ozon's own discounts.
</details>

<details>
<summary><b>🏷️ Promotions</b></summary>

- **Limit price** — a slider for every SKU. The green band is between your minimum and target price, colored ticks are
  promotion thresholds. You see which promotions the product **joins** or **leaves**, the boost and the profit per sale.
- **«Подобрать баланс»** finds the price with the highest profit over the period (profit per sale × sales).
- **«Применить в Ozon»** (Apply in Ozon) shows a summary and sends prices only after you confirm.
- **Promotion calendar** and **auto-add**: turn off Ozon's auto-adding to promotions, enable the minimum-price check,
  extend its timer.
</details>

<details>
<summary><b>📣 Ads, 🔎 Analysis, 🔍 Search</b></summary>

- **Ads** (needs the Performance API): pick a campaign → «Подобрать ставки» (Suggest bids). Each product gets an
  explanation and a bid; a bid changes by at most 25% at a time.
- **Analysis:** organic sales over 7–56 days compared with the previous period and last year, with causes and advice.
- **Search:** queries that bring buyers, query clusters, gaps in listings. Positions by region come from an optional
  parser (off by default; it stops for a day if Ozon shows a captcha and never tries to bypass it).
</details>

<details>
<summary><b>📦 Supply, 🏬 Stock, 🧮 ABC/XYZ</b></summary>

- **Supply:** lead time, cycle and service level → «Рассчитать поставку». The result, with every calculation step
  explained, is saved to `stocks reports/`.
- **Stock:** FBS, FBO, FBW and how much to keep for 30 days, using the same rules. View only.
- **ABC/XYZ:** «Новый анализ» (New analysis) → period. A = 80% of profit, X = stable demand.
</details>

<details>
<summary><b>🤖 AI assistant</b></summary>

Ask in plain words: "How is the store doing?", "What should I restock?", "Why did SKU 2101 sales drop?". The assistant
gathers reports, prices, promotions, stock and ABC data itself and can look at live Ozon data (read-only). Requires the
free [Ollama](https://ollama.com/download) and a model with tool support: `ollama pull qwen3.5:9b` (better, ~10 GB of
memory) or `ollama pull qwen3:4b` (faster). Answers take 1–5 minutes.
</details>

<details>
<summary><b>🟣 Wildberries</b></summary>

Switch the store to Wildberries in the left column. Business summary, payout reconciliation, prices (with a "safe
discount" column), promotions (calendar, boost, payback) and supply planning — all from WB data only. The app never
changes anything in WB.
</details>

## Files, updates, moving to another computer

| Folder / file | Contents |
|---|---|
| `reports/` | Monthly reports: `Ozon/2026/…xlsx`, `WB/2026/…xlsx` |
| `ABC&XYZ reports/`, `stocks reports/` | ABC/XYZ and supply plans |
| `costs.xlsx`, `wb_costs.xlsx` | Ozon cost of goods and prices / WB cost of goods |
| `.env` | API keys |

**Updates:** the ready-made app (from 3.8.1) updates itself: it finds a new version, downloads it in the background and
installs it on the next launch or via «Настройки» → «Перезапустить и обновить» (Restart and update). Your reports, keys,
costs and settings stay. Versions before 3.8.1 need one manual update — download the new archive and replace the app.

**Moving:** run `Export_Data.bat` / `Export_Data.command` on the old computer and `Import_Data.bat` / `Import_Data.command`
on the new one. The archive contains your keys — don't share it and delete it afterwards.

## FAQ

<details>
<summary><b>"Api-key has expired" or error 401 / 403</b></summary>

Your Ozon key has expired or was deleted. Create a new one (Settings → API keys, role Admin) and paste it into the app's
Settings. For WB, check the token has the needed category (Finance for the summary).
</details>

<details>
<summary><b>"Ozon rate limit (429)"</b></summary>

The app pauses and retries on its own. If it doesn't go away, wait a few minutes or check for an update — Ozon may have
changed the method.
</details>

<details>
<summary><b>Profit in the report differs from Ozon's payout</b></summary>

Ozon books accruals by posting date, the report counts orders of the month. A small difference is normal and is shown
as a separate line; a large one usually comes from orders still awaiting settlement — rebuild the report later.
</details>

## Security

- Keys are stored only in `.env` on your computer and are excluded from Git. Never publish `.env` or a transfer archive.
- Prices, promotions, bids and discount requests go to Ozon **only after you confirm**, and the app checks they were applied.
- Wildberries is connected read-only.

## For developers

Architecture, calculations and API details (in Russian): [developer docs](docs/dev/README.md).

```bash
.venv/bin/python -m unittest discover -s tests            # tests (Windows: .venv\Scripts\python.exe)
.venv/bin/python packaging/build.py                       # build the app
.venv/bin/python packaging/demo/make_demo.py              # demo data for screenshots
.venv/bin/python packaging/demo/run_demo.py --native      # the app on demo data
```

## Contributing and license

Found a bug or missing a feature — [open an issue](https://github.com/Alator2001/OzonReportX/issues/new/choose).
See [CONTRIBUTING.md](CONTRIBUTING.md) for code changes. If the app helps you, give it a ⭐ so other sellers can find it.

License: [GNU GPL v3](LICENSE) — free to use, study and modify; if you distribute a modified version, you must publish
its source under the same license.
