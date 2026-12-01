# 数据来源与口径说明（美国部分：联邦基金利率 & CPI）

- 项目：`cn-us-rates-cpi-chart`。本文档只覆盖美国两组数据；中国数据由另一位作者负责，不在本文范围。
- 取数与核对时间（北京时间，UTC+8）：**2026-12-01 09:20–09:41**；取数脚本最后一次运行 **2026-12-01 09:38**。
- 取数脚本：`scripts/fetch_us_data.py`（Python 标准库实现，一条命令 `python D:/code/cn-us-rates-cpi-chart/scripts/fetch_us_data.py` 即可重建下列三个数据文件，并原样保存原始下载）。
- 本文档所有数字均来自实际下载、原样保存在 `data/raw/_download/` 的文件；未做任何手工填数、插值或估算。

## 一、产出文件一览

| 文件 | 表头 | 月份区间 | 数据行数（另含 1 行表头） | 说明 |
|---|---|---|---|---|
| `data/raw/us_fedfunds_monthly.csv` | `date,rate` | 1989-01 ~ 2026-10 | 454 | 有效联邦基金利率（月度平均，%） |
| `data/raw/us_cpi_index_sa.csv` | `date,index` | 1989-01 ~ 2026-10 | 453 | CPI-U 全项目季调指数（1982-84=100）；**缺 2025-10** |
| `data/raw/us_cpi_yoy.csv` | `date,yoy` | 1990-01 ~ 2026-09 | 440 | 由指数计算的 12 个月同比（%，4 位小数）；**缺 2025-10、2026-10** |

- 统一格式：UTF-8 无 BOM、逗号分隔、日期一律 `YYYY-MM-DD`（每月记为当月 1 日）、LF 换行；利率与指数保持下载源原样精度，同比 4 位小数。
- **最新月**：抓取时点（2026-12-01）FRED 上 FEDFUNDS 与 CPIAUCSL 的最新月均为 **2026-10**（FEDFUNDS 2026-11 月均值尚未发布；CPI 2026-11 定于 2026-12-10 发布，见 BLS 发布日程）。若与预期不同，以实际下载为准——本次两者均为 2026-10。
- 数值示例：首行 `1989-01-01,9.12`（利率）、`1989-01-01,121.200`（指数）、`1990-01-01,5.1980`（同比）；末行 `2026-10-01,3.88`、`2026-10-01,337.476`、`2026-09-01,3.7173`。

## 二、序列 1：有效联邦基金利率（FEDFUNDS）

| 项 | 内容 |
|---|---|
| FRED 序列 | FEDFUNDS — Federal Funds Effective Rate |
| 发布机构 | 美联储理事会（Board of Governors of the Federal Reserve System），H.15 Selected Interest Rates 发布；每日有效利率由纽约联储计算 |
| FRED 页面 | https://fred.stlouisfed.org/series/FEDFUNDS |
| 实际下载 URL | https://fred.stlouisfed.org/graph/fredgraph.csv?id=FEDFUNDS |
| 原始文件 | `data/raw/_download/FEDFUNDS.csv`（1954-07 ~ 2026-10，868 个观测，13,975 字节，全历史） |
| 口径说明 | 有效联邦基金利率（EFFR）：联邦基金市场隔夜交易经纽约联储经纪商成交的**加权平均利率**。本序列为 EFFR 的**月度平均值**，单位 %。H.15 官方脚注（1996-07-01 发布稿）：日度有效利率为 “a weighted average of rates on trades through N.Y. brokers”，月度值 “include each calendar day in the month”（月均按日历日而非交易日计算） |
| 抓取时间 | 2026-12-01 09:37–09:38（北京时间，脚本运行） |
| 首末月 | 1989-01（9.12）~ 2026-10（3.88），454 行 |
| 交叉核对 | 第五节 b：1996/1999/2000/2007 四个月与 H.15 **原始发布稿**逐月完全一致；2019-07、2026-10 与纽约联储 EFFR API 完全一致 |
| 已知问题 | ① 2026-11 月均值抓取时尚未发布；② 纽约联储 API 的 2000 年代早期月份“交易日日均”与 H.15“日历日月均”差 ±0.02 pp（详见第五节 b，FRED 与 H.15 一致，不受影响） |

## 三、序列 2：CPI-U 全项目季调指数（CPIAUCSL）

| 项 | 内容 |
|---|---|
| FRED 序列 | CPIAUCSL — Consumer Price Index for All Urban Consumers: All Items in U.S. City Average |
| 发布机构 | 美国劳工统计局（U.S. Bureau of Labor Statistics, BLS），经 FRED 分发；对应 BLS 序列号 **CUSR0000SA0** |
| FRED 页面 | https://fred.stlouisfed.org/series/CPIAUCSL |
| 实际下载 URL | https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCSL |
| 原始文件 | `data/raw/_download/CPIAUCSL.csv`（1947-01 ~ 2026-10，957 个有值观测，17,782 字节） |
| 口径说明 | CPI-U 全项目（all items）、美国城市平均、**季调（SA）**、指数基准 1982-84=100、月度。BLS 2026-10 新闻稿同样标注 “(1982-84=100)” |
| 抓取时间 | 2026-12-01 09:37–09:38（北京时间） |
| 首末月 | 1989-01（121.200）~ 2026-10（337.476），453 行 |
| 交叉核对 | 第五节 c：BLS API 值级比对 81 个月全部一致；最新新闻稿的季调环比 7 个月、NSA 指数水平完全一致 |
| 已知问题 | ① **2025-10 官方缺失**：BLS 因 2025 年 10 月拨款中断（政府停摆）未采集当月价格数据。2026-10 新闻稿原文：“BLS did not collect survey data for October 2025 because of a lapse in appropriations… BLS could not publish October 2025 indexes”；BLS API 该月脚注 “Data unavailable due to the 2025 lapse in appropriations”。本文件如实缺 2025-10 行，**不补数**。② 季调指数会回溯修订：BLS 每年 1 月更新季调因子并修订近 5 年数据（2026-01 已重算 2021–2025），故 2021–2025 数值未来可能小幅变动，2020 年及以前视为终值 |

## 四、序列 3：CPI 同比（派生序列，`us_cpi_yoy.csv`）

- 计算式：`yoy = (index_t / index_{t-12} - 1) * 100`，4 位小数，数值取自 `us_cpi_index_sa.csv`。
- 区间：1990-01 ~ 2026-09，440 行。首行 1990-01 = 5.1980（=127.500/121.200-1）；末行 2026-09 = 3.7173（=336.298/324.245-1）。
- **缺两行**：2025-10（当月指数缺失）、2026-10（基期 2025-10 缺失）。这与 BLS 官方一致——BLS 自己也无法发布 2026-10 的 12 个月同比（2026-10 新闻稿 Table A 该列为 “-”，并说明原因）。画图时这两个月为空点，属数据真实状态。
- 脚本内置核对：每次运行都与 FRED 官方同比序列比对（见第五节 a），本次 440 个月最大差 0.000005 pp。

## 五、交叉核对（三项，全部基于实际下载的文件）

### a. CPI 同比：自算 vs FRED 官方同比序列

- 对照物：FRED “Percent Change from Year Ago”，实际下载 URL
  `https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCSL&transformation=pc1`
  （原始文件 `data/raw/_download/CPIAUCSL_pc1.csv`，表头 `observation_date,CPIAUCSL_PC1`，5 位小数，1948-01 ~ 2026-09 共 944 个有值观测）
- 结果：覆盖 **440 个月**（1990-01 ~ 2026-09），**全精度最大绝对差 0.000005 个百分点**（1994-04：自算 2.364395 vs FRED 2.36439）；落盘 4 位小数版与 FRED 5 位小数的最大差 0.00005 pp（2026-04，纯显示舍入）。双方都无值的月份均为 2025-10、2026-10，完全吻合。
- 结论：**自算同比与 FRED 官方转换数值等价**。
- 实测坑位（重要）：任务书给的 URL 参数 `&units=pc1` 会被 fredgraph.csv **静默忽略**——实测（curl 走代理 / curl 直连 / python urllib 共 3 种方法）返回的都是未转换的原指数，而 `cosd` 等参数正常生效；有效参数是 **`transformation=pc1`**。取数脚本已按 `transformation=pc1` 实现，并在下载后校验表头含 `CPIAUCSL_PC1`（未生效会告警）。

### b. 联邦基金利率：FEDFUNDS vs 美联储官方发布

抽样 **6 个月、横跨 1990/2000/2010/2020 四个年代**，双官方来源：

| 月份 | 官方来源（原始文件在 `_download/`） | 官方值 | FRED FEDFUNDS | 差 |
|---|---|---|---|---|
| 1996-06 | H.15 发布稿 1996-07-01（h15_19960701.html） | 5.27 | 5.27 | 0.00 |
| 1999-07 | H.15 发布稿 1999-08-02（h15_19990802.html） | 4.99 | 4.99 | 0.00 |
| 2000-07 | H.15 发布稿 2000-08-07（h15_20000807.html） | 6.54 | 6.54 | 0.00 |
| 2007-08 | H.15 发布稿 2007-09-04（h15_20070904.html） | 5.02 | 5.02 | 0.00 |
| 2019-07 | 纽约联储 EFFR API，22 个交易日均值 2.4027（effr_daily_2019-07.json） | 2.40 | 2.40 | 0.00 |
| 2026-10 | 纽约联储 EFFR API，21 个交易日均值 3.8800（effr_daily_2026-10.json） | 3.88 | 3.88 | 0.00 |

- H.15 发布稿 URL 形如 `https://www.federalreserve.gov/releases/h15/19960701/`（日期为发布日，稿内 “Federal funds (effective)” 行的行末列为上一完整月的月度平均）。
- 纽约联储 API：`https://markets.newyorkfed.org/api/rates/unsecured/effr/search.json?startDate=…&endDate=…`（本次保存 2000-07、2007-08、2019-07、2026-10 四个月的原始 JSON）。
- 如实记录的补充发现：纽约联储 API 在 **2000-07（20 个交易日均值 6.5185→6.52）与 2007-08（23 个交易日均值 5.0352→5.04）** 与 H.15 月均（6.54、5.02）相差 **±0.02 pp**。原因：H.15 月度平均按**日历日**计算（官方脚注 “monthly figures include each calendar day in the month”），而 API 只提供**交易日**的 EFFR；两来源的逐日值本身一致（例如 2007-08-31 两者均为 4.96）。**FRED FEDFUNDS 与 H.15 官方月度口径完全一致**，与纽约联储 API 在近年月份也完全一致。
- 结论：FEDFUNDS 与美国官方发布**一致**（H.15 抽查 4 个月精确相等，纽约联储 API 抽查 2 个月精确相等）。

### c. CPI 最新值：BLS 最新新闻稿 / BLS API

- **最新 CPI 新闻稿**（2026-10 数据，2026-11-10 发布）：https://www.bls.gov/news.release/cpi.nr0.htm（存 `_download/bls_cpi_news_release_2026-10.md`）
  - NSA 全项目指数 2026-10 = **337.511**；FRED CPIAUCNS 2026-10 = **337.511**（完全一致）。
  - Table A 季调环比（2026-04 ~ 2026-10 共 7 个月）：我方由指数计算的环比四舍五入到 1 位小数后与 BLS **全部一致**（0.6 / 0.5 / -0.4 / 0.1 / 0.4 / 0.6 / 0.4）。
- **最新可得的官方 12 个月同比**（2026-09 新闻稿，2026-10-14 发布）：https://www.bls.gov/news.release/archives/cpi_10142026.htm（存 `_download/bls_cpi_news_release_2026-09.md`）
  - BLS 官方：12 个月同比（NSA 口径）2026-09 = **3.7%**、2026-08 = **3.4%**。
  - 我方 NSA 自算（CPIAUCNS）：2026-09 = 3.7377%（四舍五入 3.7）、2026-08 = 3.3965%（四舍五入 3.4）——**与官方一致**（差 < 0.04 pp，系新闻稿取整到 0.1 的舍入差）。
  - 我方落盘的 SA 同比：2026-09 = 3.7173%、2026-08 = 3.3530%。SA 与 NSA 口径差约 0.02–0.04 pp 属正常（BLS 新闻稿头条同比为未季调口径）。
  - 2026-10 的官方同比**不存在**：因 2025-10 指数缺失，BLS 无法发布（新闻稿明示），我方同比序列同样止于 2026-09，口径一致。
- **BLS API 值级核对**（`https://api.bls.gov/publicAPI/v1/timeseries/data/`，独立于 FRED 的同一序列）：
  - CUSR0000SA0（应等于 FRED CPIAUCSL）：1989–1990（24 个月）、2008–2009（24 个月）、2024–2026（33 个月）**全部一致，0 处不符**。
  - CUUR0000SA0（应等于 FRED CPIAUCNS）：2024–2026（33 个月）全部一致。
  - 2025-10 在 BLS API 中也标记为缺失（脚注 “Data unavailable due to the 2025 lapse in appropriations”）——再次确认缺口为官方事实。

## 六、已知问题与注意事项（汇总）

1. **2025-10 CPI 缺口**（最重要）：BLS 因 2025 年拨款中断未采集 2025 年 10 月数据。影响：指数文件缺 2025-10 行；同比文件缺 2025-10 与 2026-10 两行，同比止于 2026-09。官方同样无法发布 2026-10 同比。**不要用估算值补这两个月**；下游画图应把空点留空（或断线）。
2. 季调指数的回溯修订：BLS 每年 1 月重算季调因子并修订近 5 年（2026-01 已重算 2021–2025）。重跑脚本时 2021–2025 区间数值可能小幅更新；2020 年及以前视为终值。
3. SA 与 NSA 口径差：本项目同比基于**季调**指数；BLS 新闻稿头条同比为**未季调**。实测差 0.02–0.04 pp（2026-08/09），属正常口径差，不是数据错误。
4. FEDFUNDS 月均按**日历日**平均（H.15 口径）；纽约联储 API 只给交易日值，2000 年代早期月份日均会与月均差 ±0.02 pp——核对/引用以 H.15 为准。
5. fredgraph.csv 的 `units=` 参数被静默忽略，同比转换必须用 `transformation=pc1`（脚本已内置并做表头校验）。
6. BLS API 无 key 时：GET 的 `startyear/endyear` 对较早年份会被忽略（实测请求 1989–1990 返回的是最近约 3 年数据）；取历史年份要用 POST。bls.gov 的 HTML 页面对 curl 有反爬（403 / “website is busy”），加 `Accept: application/json` 头后 API 可用 curl 访问；新闻稿正文本次经 web 抓取通道获得。
7. 网络环境备注：FRED 直连与走本机代理均可访问；db.nomics.world 超时不可用（环境实测，未采用其数据）。
8. 时效：FEDFUNDS 2026-11、CPI 2026-11 抓取时未发布（CPI 2026-11 于 2026-12-10 发布）。重跑 `scripts/fetch_us_data.py` 即可滚动更新到最新月。

## 七、原始文件清单（`data/raw/_download/`，原样字节保存，供追溯）

| 文件 | 来源 URL | 用途 |
|---|---|---|
| FEDFUNDS.csv | fred.stlouisfed.org/graph/fredgraph.csv?id=FEDFUNDS | 数据源（利率） |
| CPIAUCSL.csv | fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCSL | 数据源（CPI 季调指数） |
| CPIAUCSL_pc1.csv | …?id=CPIAUCSL&transformation=pc1 | 核对 a |
| CPIAUCNS.csv | …?id=CPIAUCNS | 核对 c（未季调指数） |
| effr_daily_2000-07.json / 2007-08 / 2019-07 / 2026-10.json | markets.newyorkfed.org/api/rates/unsecured/effr/search.json | 核对 b |
| h15_19960701.html / h15_19990802.html / h15_20000807.html / h15_20070904.html | federalreserve.gov/releases/h15/<发布日期>/ | 核对 b（H.15 原始发布稿） |
| bls_cpi_news_release_2026-10.md / 2026-09.md | bls.gov/news.release/cpi.nr0.htm；bls.gov/news.release/archives/cpi_10142026.htm | 核对 c |
| bls_api_CUSR0000SA0_1989_1990.json / _2008_2009.json / _2024_2026.json | api.bls.gov/publicAPI/v1/timeseries/data/（POST） | 核对 c（值级） |
| bls_api_CUUR0000SA0_2024_2026.json | 同上 | 核对 c（值级，NSA） |
