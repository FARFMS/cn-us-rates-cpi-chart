# 中美利率与 CPI 四曲线（exe 单文件程序 + Excel 工作簿）

一个**双击即用**的 Windows 小程序 `dist/中美利率与CPI四曲线.exe`：1990-01 至今
中国利率 / 中国 CPI 同比 / 美国联邦基金利率 / 美国 CPI 同比四组月度数据，以时间为
横轴画四条曲线。不需要安装 Python、Excel 或任何运行库；不联网也能看图，联网只为
更新数据。

作者：王虹峰 <wanghongfeng@mozihealthcare.cn>

## 怎么用（收件人）

1. **双击 `中美利率与CPI四曲线.exe`**（Windows 10/11，无需管理员授权）。
   首屏就是全跨度四曲线 + 四个最新读数卡。
2. 鼠标悬停曲线看数值；滚轮缩放、拖动平移、双击复位；「预设」下拉切换
   近 1/3/5/10 年、2000 年以来、全部（选「自定义」后起止年月变为可编辑）；
   复选框逐条显隐曲线（隐藏项图例置灰）。
3. 数据会**自动更新**：启动时后台自动检查一次，也可随时点蓝色「更新数据」按钮。
   结果显示在按钮下方的状态行（不弹窗打断你）。
4. 「添加数据」可手工补录一个月（填已有的月份则覆盖该值）；空值 = 该月曲线断开
   （官方未发布），不会画成 0。
5. 「恢复内置数据」：清空全部手工补录、**删除已下载的联网快照**，数据回到程序内置
   版本（内置数据与仓库 `data/raw` 逐值一致，1990-01 起）。之后想再联网取最新，
   点「更新数据」即可。

## 数据来源与口径（四列同工作簿，详见 docs/）

| 列 | 口径 | 来源 |
| --- | --- | --- |
| 中国利率 | 一年期贷款基准利率；2019-08 起 1 年期 LPR；每月最后一天生效值 | 中国人民银行、中国货币网 |
| 中国CPI同比 | 月度同比；1998 起国家统计局“上年同月=100”（1 月有值）；1990-01~1997-12 取 IMF（IFS）推算值（分段标注） | 国家统计局、IMF |
| 美国联邦基金利率 | 有效联邦基金利率月度均值 | 纽约联储 / FRED（FEDFUNDS） |
| 美国CPI同比 | CPIAUCSL（季调）指数的 12 个月同比 | 美国劳工统计局（BLS） |

口径全文见 `docs/REQUIREMENTS.md`（A2–A8 假设），逐来源核对记录见
`docs/DATA_SOURCES_CN.md` / `docs/DATA_SOURCES_US.md`。

## 更新机制（程序只访问两个主机）

程序本身不直连任何发布机构。本仓库（私有）的 GitHub Actions 定时任务
**每 4 小时**跑一次取数脚本，比对后把数据快照（data.csv + meta.json + README）
推送到**公开**快照仓库 `FARFMS/cn-us-rates-cpi-data`（只有数据与来源说明，
无代码无凭据）。exe 联网更新时只访问：

- `api.github.com`（查快照仓库最新提交号；失败时退回按分支名取）
- `cdn.jsdelivr.net`（按提交号取快照——立即生效、响应带 immutable 缓存头）

“实时”即官方发布后最迟约 4 小时进入快照，打开程序即最新。下载的快照经
逐项校验（表头、逐月连续、数值、sha256、不早于当前数据）后存在用户数据目录
`%LOCALAPPDATA%\中美利率与CPI四曲线`（`online_data.csv` / `online_meta.json`），
坏快照一律拒绝并保留现有数据。

### 状态行各类结果的含义

| 状态行文案 | 含义 |
| --- | --- |
| 已更新：数据截至 …（来源：公共数据快照） | 取到更新的快照，曲线与读数已延伸并保存，重启仍在 |
| 数据已是最新（截至 …） | 快照不比本地新——正常态，不是失败 |
| 已取到公共快照（提交号查询受限…可能略有延迟） | 查提交号被限额/超时，已改按分支名取（CDN 约半日缓存），数据仍可用 |
| 更新失败：无法连接网络（域名解析失败或网络不可达） | 断网或网络不可用——现有数据不受影响，恢复网络后重试 |
| 更新失败：连接或读取超时 | 网络太慢——现有数据不受影响，稍后重试 |
| 更新失败：快照尚未发布或地址不可用（HTTP …）/ 内容校验未通过（…） | 快照还没发布或内容损坏——已拒绝并保留现有数据 |
| 本次快照：美国数据源（FRED/BLS）当时未取到，沿用既有数据 | 快照可用，但生成时美国一侧取数失败（哪一家会写明）；数据照常使用 |
| 本地快照已损坏（…），已改用内置数据 | 上次下载的快照文件坏了——启动时忽略它，联网成功后自愈 |
| 用户数据第 N 行格式不对，已忽略 | 手工补录文件里有坏行——好行不受影响 |

失败与降级类状态行用暖色显示（正常态为灰色说明色）。

## 重建与自测（开发者）

```bash
# 重建 exe（一条命令，Windows 自带 csc，零第三方依赖）
uv run --with openpyxl --with pywin32 python scripts/build_exe.py

# exe 离线自测（11 步：内置数据逐值、补录、显隐、窗口、程序集、无污染、
# 一条命令重建等价、截图像素、几何、三段回归）
uv run --with openpyxl --with pywin32 python tests/exe_selftest.py

# exe 联网自测（16 步：127.0.0.1 模拟服务覆盖成功/退回/坏数据/超时/预算/
# 恢复内置/损坏自愈等 + 真实联网冒烟双态断言）
uv run --with openpyxl --with pywin32 python tests/exe_online_test.py

# 生成快照三件套（Actions 同一脚本；--check 只自检不写文件）
python scripts/build_snapshot.py --check
```

## Excel 工作簿版本（并存交付物）

`中美利率与CPI四曲线.xlsx`（无宏无外部链接）仍在仓库根目录：打开即看、
末尾追加数据后曲线与「最新读数」自动延伸（「数据」表一行一个月，只填有官方
新值的列）；`总览!C10` 选区间、第 14 行复选框控显隐。重建与三段自测：

```bash
uv run --with openpyxl --with pywin32 python scripts/build_workbook.py
uv run --with openpyxl --with pywin32 --with pillow python tests/run_all.py
```

（工作簿的详细用法与注意点见工作簿「说明」表。）

## 仓库结构（摘要）

```
dist/中美利率与CPI四曲线.exe   成品程序（单文件）
app/*.cs                       C# 5 / .NET 4.8 源码（零 NuGet；OnlineUpdate.cs 为联网更新）
scripts/build_exe.py           一条命令重建 exe
scripts/build_workbook.py      一条命令重建工作簿
scripts/build_snapshot.py      生成快照三件套（data.csv / meta.json / README.md）
scripts/fetch_cn_data.py 等    取数脚本（只写 data/raw；Actions 与本地共用）
.github/workflows/update-snapshot.yml  每 4 小时的快照发布定时任务
data/raw/*.csv                 四组月度数据（快照与 exe 内置数据同源同口径）
data/raw/_download/            取数原始下载留档（可追溯证据）
tests/exe_selftest.py          exe 离线自测
tests/exe_online_test.py       exe 联网自测（模拟服务 + 真实冒烟）
tests/run_all.py 等            工作簿三段自测（structure / data / com）
docs/                          需求（REQUIREMENTS）、口径（DATA_SOURCES_*）、设计（DESIGN）
```

> 私钥不落本机：快照发布用的部署密钥只存在于代码仓库的 Actions secrets，
> 快照仓库与 exe 里都没有任何账号或密钥。
