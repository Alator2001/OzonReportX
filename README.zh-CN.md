<div align="center">

<img src="img/ozonreportx-icon.png" width="112" alt="OzonReportX">

# OzonReportX

**面向 Ozon 和 Wildberries 卖家的免费桌面应用：利润、价格、促销和库存，一个窗口全部搞定，数据只在您自己的电脑上。**

[![最新版本](https://img.shields.io/github/v/release/Alator2001/OzonReportX?label=版本)](https://github.com/Alator2001/OzonReportX/releases/latest)
[![下载量](https://img.shields.io/github/downloads/Alator2001/OzonReportX/total?label=下载)](https://github.com/Alator2001/OzonReportX/releases)
[![许可证 GPL-3.0](https://img.shields.io/github/license/Alator2001/OzonReportX?label=许可证)](LICENSE)
![Windows 和 macOS](https://img.shields.io/badge/Windows%20%7C%20macOS-开箱即用-0E6B5C)

### [⬇️ 下载 Windows 和 macOS 版本](https://github.com/Alator2001/OzonReportX/releases/latest)

无需安装 Python · 数据不离开您的电脑 · 开源

[Русский](README.md) · [English](README.en.md) · **中文**

</div>

<p align="center"><img src="img/screens/dashboard.jpg" alt="经营概览：当月营收、净利润、利润率、Ozon 费用和回款" width="900"></p>

OzonReportX 通过官方 API 自动从您的 Ozon（以及 Wildberries）卖家后台拉取数据，计算**每笔订单的净利润**、
**单品经济模型**和**价格**，并告诉您应该调整什么。一切都在本地运行：API 密钥和报表只保存在您的电脑上，
未经您确认，不会向 Ozon 发送任何更改。

- 💸 **您实际赚了多少** —— 营收减去佣金、物流、广告、仓储和商品成本，按订单和按月计算。
- ✅ **Ozon 是否已全额结算** —— 回款核对显示哪些月份 Ozon 已经付清、还欠多少。
- 🏷️ **参加促销不亏本** —— 每个商品在某个价格下会进入哪些促销、能赚多少，一目了然。
- 📦 **发多少货、备多少库存** —— Ozon、WB 仓库和自有仓库的库存与需求。
- 🔒 **免费，不上云** —— 您无需把卖家后台的密钥交给第三方服务。

> 应用界面为俄语（面向俄罗斯电商平台的卖家）。下文中的按钮名称以俄语原文加引号给出，方便您在界面中找到。
> 截图使用的是虚构的演示店铺，数据来自 [`packaging/demo`](packaging/demo)。

## 目录

- [功能一览](#功能一览)
- [三步安装](#三步安装)
- [连接卖家后台](#连接卖家后台)
- [商品成本：costs.xlsx](#商品成本costsxlsx)
- [各模块详细说明](#各模块详细说明)
- [文件、更新与迁移](#文件更新与迁移)
- [常见问题](#常见问题)
- [安全](#安全)
- [开发者](#开发者)

## 功能一览

### 📊 经营概览与 Excel 报表
当月营收、净利润、利润率、Ozon 的各项费用和回款。每个月都会保存为 Excel 文件：首先是易读的汇总页，
然后是全部订单、广告和订单外费用。还可以按月查看利润和流水趋势图。

<p align="center"><img src="img/screens/excel.jpg" alt="月度 Excel 报表的汇总页" width="820"></p>

### 💰 价格与折扣
根据您的目标利润率和 **Ozon 对该商品的当前佣金率**，计算每个商品的最低价和理想价。低于最低价的商品会标红。
买家的折扣申请附带“批准 / 拒绝”建议。

<p align="center"><img src="img/screens/prices.jpg" alt="价格：折扣申请和带利润率的价格表" width="900"></p>

### 🏷️ 促销与限价
自 2026 年 10 月起，Ozon 用一个“限价”决定商品参加哪些促销。拖动滑块即可看到商品会进入哪些促销、获得多少流量加成、
每单利润是多少。**«Подобрать баланс»**（寻找平衡）会找出在一段时间内利润最高的价格。

<p align="center"><img src="img/screens/promo.jpg" alt="限价：每个商品一个滑块，显示各促销门槛" width="900"></p>

### 🏬 库存与补货计划
Ozon 和 Wildberries 合并在一张表里：自有仓库、Ozon 仓库（FBO）和 WB 仓库（FBW）各有多少货，
未来 30 天需要备多少。FBO 补货计划按仓库拆分，并考虑季节性。

<p align="center"><img src="img/screens/stocks.jpg" alt="Ozon 和 WB 的库存及需备数量" width="900"></p>

### 🧮 ABC/XYZ 分析
哪些商品贡献利润（A/B/C），需求有多稳定（X/Y/Z）。矩阵告诉您哪些商品必须常备，哪些可以考虑下架。

<p align="center"><img src="img/screens/abc.jpg" alt="ABC × XYZ 矩阵" width="900"></p>

### 更多功能
| | |
|---|---|
| 📣 **广告** | 按商品经济模型给出按点击付费（CPC）出价：每次点击最多能付多少仍然盈利 |
| 🔎 **分析** | 商品在没有广告时为什么卖得好或不好：库存、价格、价格指数、商品卡片、转化漏斗、季节性 |
| 🔍 **搜索** | 买家通过哪些搜索词找到您的商品，商品卡片缺少哪些关键词；按地区查看排名 |
| 🤖 **AI 助手** | 用自然语言询问店铺情况 —— 通过 Ollama 运行本地模型，数据不离开您的电脑 |
| 🟣 **Wildberries** | WB 的经营概览、回款核对、价格、促销和库存计划 |

## 三步安装

1. 从[最新版本](https://github.com/Alator2001/OzonReportX/releases/latest)页面**下载压缩包**：

   | 系统 | 文件 |
   |---|---|
   | Windows 10/11 | `OzonReportX-…-Windows.zip` |
   | Apple M1–M4 芯片的 Mac | `OzonReportX-…-macOS-arm64.zip` |
   | Intel 芯片的 Mac | `OzonReportX-…-macOS-x86_64.zip` |

2. **运行。** Windows：解压后打开 `OzonReportX.exe`（如果出现“Windows 已保护你的电脑”，点击“更多信息”→“仍要运行”）。
   macOS：把 `OzonReportX.app` 拖到“应用程序”，首次运行时右键 → “打开”（应用没有 Apple 证书签名）。
3. **连接卖家后台并填写商品成本** —— 设置向导会自动打开。然后进入 «Бизнес-сводка»（经营概览），
   选择月份，点击 **«Сформировать отчёт»**（生成报表）。

您的数据（报表、`costs.xlsx`、密钥、设置）保存在 **文稿/OzonReportX** 文件夹中，升级时不会丢失。
可以在 «Настройки»（设置）→ «Папка с данными»（数据文件夹）中更换位置。

<details>
<summary><b>从源码运行（Python）</b></summary>

1. 从 [python.org](https://www.python.org/downloads/) 安装 **Python 3.14**（Windows 上请勾选 “Add python.exe to PATH”；
   macOS 也可以用 `brew install python@3.14`）。
2. 下载源码压缩包或使用 `git clone`。
3. 运行 `OzonReportX_UI.bat`（Windows）或 `OzonReportX_UI.command`（macOS）。首次启动时程序会自动创建环境并安装依赖，
   需要几分钟。

macOS 上如果 `.command` 提示没有执行权限，请在程序文件夹中运行 `chmod +x *.command`。
</details>

## 连接卖家后台

首次启动时会打开设置向导，之后可在 «Настройки» → «Настроить подключения»（设置 → 配置连接）中修改。
可以先连接一个平台，其他的以后再连。

| 内容 | 获取位置 | 用途 |
|---|---|---|
| **Ozon Client ID 和 API 密钥** | Ozon 卖家后台 → [设置 → API 密钥](https://seller.ozon.ru/app/settings/api-keys)，角色选 **Admin** | 所有 Ozon 相关功能。密钥只显示一次，请立即保存 |
| **Ozon Performance Client ID 和 Secret**（可选） | Ozon 卖家后台 → 推广 → API | 报表中的广告支出、广告模块 |
| **Wildberries API 令牌**（可选） | WB 卖家后台 → API 集成 → 创建令牌 → 手动集成 | Wildberries 模块。只读权限即可；类别：财务、价格与折扣、分析、统计、内容、Marketplace |

> **为什么需要 Admin：** 除了读取数据，应用还会在您确认后修改价格、促销参与和折扣申请，而 Ozon 的细分角色无法覆盖所需的全部接口。
> **Ozon 密钥有有效期。** 如果看到 “Api-key has expired”，请生成新密钥并粘贴到设置中。

密钥保存在数据文件夹中的 `.env` 文件里，不会发送到其他任何地方。

## 商品成本：costs.xlsx

这是您的商品清单 —— 没有它，应用无法计算利润和价格。需要一个名为 **«Основной»** 的工作表，包含两列：

| Артикул（货号） | Себестоимость（单件成本） |
|---|---|
| 2101 | 260 |
| 2102 | 340 |

**Артикул** 是您在 Ozon 上的货号（`offer_id`），**Себестоимость** 是一件商品的成本（卢布）。其余列由应用自动填写。
也可以直接在应用中修改成本：«Цены и скидки»（价格与折扣）→ 表格 → «Сохранить изменения»（保存更改）。

## 各模块详细说明

<details>
<summary><b>📊 经营概览</b></summary>

选择月份 → **«Сформировать отчёт»**。应用会加载 FBS 和 FBO 订单、Ozon 结算、广告和仓储费用，
并把报表保存到 `reports/Ozon/<年>/<月> <年>.xlsx`。

- 加载需要几分钟：Ozon 对 API 请求频率有限制。
- Ozon 的结算会延迟入账。应用会在月末后 21 天内持续补取；尚未结算的订单标记为“等待结算”，不计入利润。
  建议 2–3 周后重新生成上个月的报表，数字会更准确。
- **回款核对：** Ozon 的回款按月份从早到晚依次抵扣 —— 先抵商品成本，再抵利润。需要从开店起每个月的报表。
</details>

<details>
<summary><b>💰 价格与折扣</b></summary>

- 设置**最低**和**目标利润率**（例如 0.17 和 0.30）并保存。每次进入该模块，应用都会重新计算最低价和理想价，
  并从 Ozon 拉取当前价格（最多每 5 分钟一次）。
- 佣金采用 Ozon 对每个商品的当前费率（若商品参加流量加成促销，已包含加成费用）；物流费用取自上个月的报表。
- **«Мин. цены в Ozon»** 会把最低价发送到 Ozon，并开启 30 天的“自动加入促销时遵守最低价”，Ozon 不会以低于该价格把商品加入促销。
  30 天后请再按一次 —— Ozon 会自动关闭该设置。
- **折扣申请**在进入模块时加载。若申请价格不低于您的最低价，应用建议批准。«Обработать автоматически»（自动处理）
  会批准推荐的申请，并**拒绝**其余申请。

应用中的价格都是**卖家价格** —— Ozon 依此计算佣金和回款。买家看到的是扣除 Ozon 自有折扣后的价格。
</details>

<details>
<summary><b>🏷️ 促销</b></summary>

- **限价** —— 每个货号一个滑块。绿色区间位于最低价和理想价之间，彩色刻度是各促销的门槛价。
  可以看到商品会**进入**或**退出**哪些促销、流量加成和每单利润。
- **«Подобрать баланс»** 找出一段时间内利润最高的价格（每单利润 × 销量）。
- **«Применить в Ozon»**（应用到 Ozon）先显示汇总，确认后才发送价格。
- **促销日历**和**自动加入**：关闭 Ozon 的自动加入促销、启用最低价保护、延长其计时器。
</details>

<details>
<summary><b>📣 广告、🔎 分析、🔍 搜索</b></summary>

- **广告**（需要 Performance API）：选择广告活动 → «Подобрать ставки»（建议出价）。每个商品都有解释和出价，
  单次调整不超过 25%。
- **分析：** 7–56 天的自然销量与上一周期和去年同期对比，给出原因和建议。
- **搜索：** 带来买家的搜索词、语义聚类、商品卡片的缺口。按地区的排名由可选的解析器采集（默认关闭；
  如果 Ozon 出现验证码，会暂停一天，绝不尝试绕过）。
</details>

<details>
<summary><b>📦 补货、🏬 库存、🧮 ABC/XYZ</b></summary>

- **补货：** 填写交货周期、备货周期和服务水平 → «Рассчитать поставку»。结果连同每一步计算说明保存到 `stocks reports/`。
- **库存：** FBS、FBO、FBW 以及未来 30 天需备数量，规则与补货一致。仅查看。
- **ABC/XYZ：** «Новый анализ»（新分析）→ 选择时间段。A = 80% 的利润，X = 需求稳定。
</details>

<details>
<summary><b>🤖 AI 助手</b></summary>

用自然语言提问：“店铺情况怎么样？”“需要补什么货？”“货号 2101 的销量为什么下降？”。助手会自动收集报表、价格、促销、
库存和 ABC 数据，必要时还会查看 Ozon 的实时数据（只读）。需要免费的 [Ollama](https://ollama.com/download)
和支持工具调用的模型：`ollama pull qwen3.5:9b`（效果更好，约 10 GB 内存）或 `ollama pull qwen3:4b`（更快）。
回答需要 1–5 分钟。
</details>

<details>
<summary><b>🟣 Wildberries</b></summary>

在左侧栏把店铺切换到 Wildberries。经营概览、回款核对、价格（含“可设置折扣”列）、促销（日历、流量加成、回本情况）
和补货计划 —— 全部只基于 WB 数据。应用不会修改 WB 中的任何内容。
</details>

## 文件、更新与迁移

| 文件夹 / 文件 | 内容 |
|---|---|
| `reports/` | 月度报表：`Ozon/2026/…xlsx`、`WB/2026/…xlsx` |
| `ABC&XYZ reports/`、`stocks reports/` | ABC/XYZ 分析和补货计划 |
| `costs.xlsx`、`wb_costs.xlsx` | Ozon 商品成本和价格 / WB 商品成本 |
| `.env` | API 密钥 |

**更新：** 打包版（3.8.1 起）会自动更新：在后台下载新版本，下次启动时或通过 «Настройки» → «Перезапустить и обновить»（重启并更新）安装，报告、密钥、成本和设置都会保留。3.8.1 之前的版本需手动更新一次：下载新压缩包替换应用。

**迁移到另一台电脑：** 在旧电脑上运行 `Export_Data.bat` / `Export_Data.command`，在新电脑上运行
`Import_Data.bat` / `Import_Data.command`。压缩包中含有密钥 —— 请勿公开分享，迁移后删除。

## 常见问题

<details>
<summary><b>“Api-key has expired” 或错误 401 / 403</b></summary>

Ozon 密钥已过期或被删除。请在 Ozon 后台（设置 → API 密钥，角色 Admin）生成新密钥，并粘贴到应用的设置中。
WB 请检查令牌是否开启了所需类别（经营概览需要“财务”）。
</details>

<details>
<summary><b>“Ozon 请求频率受限（429）”</b></summary>

应用会自动暂停并重试。如果一直不恢复，请稍等几分钟或检查更新 —— Ozon 可能修改了接口。
</details>

<details>
<summary><b>报表中的利润与 Ozon 回款不一致</b></summary>

Ozon 按入账日期计算结算，而报表按当月订单统计。少量差异是正常的，会单独列出；差异较大通常是因为还有订单等待结算 ——
请稍后重新生成报表。
</details>

## 安全

- 密钥只保存在您电脑上的 `.env` 中，并已排除在 Git 之外。切勿公开 `.env` 或迁移压缩包。
- 价格、促销、出价和折扣申请**只有在您确认后**才会发送到 Ozon，应用会检查更改是否生效。
- Wildberries 仅以只读方式连接。

## 开发者

架构、计算方法和 API 说明（俄语）：[开发者文档](docs/dev/README.md)。

```bash
.venv/bin/python -m unittest discover -s tests            # 测试（Windows：.venv\Scripts\python.exe）
.venv/bin/python packaging/build.py                       # 构建应用
.venv/bin/python packaging/demo/make_demo.py              # 生成截图用的演示数据
.venv/bin/python packaging/demo/run_demo.py --native      # 在演示数据上运行应用
```

## 参与与许可证

发现错误或缺少功能 —— 请[提交 issue](https://github.com/Alator2001/OzonReportX/issues/new/choose)。
代码贡献请参阅 [CONTRIBUTING.md](CONTRIBUTING.md)。如果这个应用对您有帮助，请点个 ⭐，让更多卖家找到它。

许可证：[GNU GPL v3](LICENSE) —— 可以自由使用、学习和修改；如果分发修改后的版本，必须以相同许可证公开其源代码。
