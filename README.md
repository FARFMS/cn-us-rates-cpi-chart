# 观澜 · 中美利率与 CPI 四曲线（exe 单文件程序 + Excel 工作簿）

一个**双击即用**的 Windows 小程序「观澜」（`dist/观澜.exe`，带观澜图标）：1990-01 至今
中国利率 / 中国 CPI 同比 / 美国联邦基金利率 / 美国 CPI 同比四组月度数据，以时间为
横轴画四条曲线。不需要安装 Python、Excel 或任何运行库；不联网也能看图，联网只为
更新数据。

作者：王虹峰 <wanghongfeng@mozihealthcare.cn>

## 怎么用（收件人）

1. **双击 `观澜.exe`**（Windows 10/11，无需管理员授权）。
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

程序本身不直连任何发布机构。本仓库（私有）的 GitHub Actions 工作流 update-snapshot
跑取数脚本，比对后把数据快照（data.csv + meta.json + README）推送到**公开**快照仓库
`FARFMS/cn-us-rates-cpi-data`（只有数据与来源说明，无代码无凭据）。exe 联网更新时只访问：

- `api.github.com`（查快照仓库最新提交号；失败时退回按分支名取）
- `cdn.jsdelivr.net`（按提交号取快照——立即生效、响应带 immutable 缓存头）

工作流的触发有两套，任一生效即可：

- **GitHub 原生定时**（计划 `17 */4 * * *`）：实测在本仓库从未触发——工作流
  2026-12-01 上线到 2026-12-03，连同 2026-12-02 放置的每 5 分钟一次的对照探针在内，
  约 80 个计划点没有任何运行记录；同一时段手动触发（Run workflow）和推送触发
  一直正常。
- **服务器端定时**（因此另设）：腾讯云服务器（Ubuntu，时区 Asia/Shanghai）上
  cron `47 3,7,11,15,19,23 * * *`，即北京时间每日 03:47 / 07:47 / 11:47 / 15:47 /
  19:47 / 23:47。脚本先查 update-snapshot 最近是否已有成功运行（3.5 小时内，
  判龄取该运行 created_at 与 updated_at 中较新者——创建已久、刚完成的成功运行
  也计入）或刚创建的运行（30 分钟内，含排队/进行中），有则跳过，否则调用
  workflow_dispatch 触发一次。调用用一枚细粒度令牌：仅对本仓库、仅 Actions 读写权限，只存在服务器
  `~/cnus-dispatch/dispatch_token`（权限 600）；本机、仓库和 exe 里都没有。

所以“实时”的如实说法是：官方发布后通常 4–5 小时内进入快照，以 Actions 实际运行为
准，不承诺准点。发现快照长时间没更新：到仓库 Actions → update-snapshot →
Run workflow 手动触发一次即可。

下载的快照经逐项校验（表头、逐月连续、数值、sha256、不早于当前数据）后存在用户数据
目录 `%LOCALAPPDATA%\中美利率与CPI四曲线`（`online_data.csv` / `online_meta.json`；
目录名沿用旧名，新旧版共用一份数据，升级不用迁移；目录不存在时会在首次成功更新时
自动创建，全新电脑开箱即用），坏快照一律拒绝并保留现有数据。

### 状态行各类结果的含义

| 状态行文案 | 含义 |
| --- | --- |
| 已更新：数据截至 …（来源：公共数据快照） | 取到更新的快照，曲线与读数已延伸并保存，重启仍在 |
| 数据已是最新（截至 …） | 快照不比本地新——正常态，不是失败 |
| 已取到公共快照（提交号查询受限…可能略有延迟） | 查提交号被限额/超时，已改按分支名取（CDN 约半日缓存），数据仍可用 |
| 更新失败：无法连接网络（域名解析失败或网络不可达） | 断网或网络不可用——现有数据不受影响，恢复网络后重试 |
| 更新失败：连接或读取超时 | 网络太慢——现有数据不受影响，稍后重试 |
| 更新失败：快照尚未发布或地址不可用（HTTP …）/ 内容校验未通过（…） | 快照还没发布或内容损坏——已拒绝并保留现有数据 |
| 更新失败：新数据已取到，但没能写入本机的数据文件夹（…），已保留现有数据 | 数据目录写不进去（无权限、被占用等）——鼠标悬停状态行可看数据目录完整路径与系统原因，现有数据不受影响 |
| 本次快照：美国数据源（FRED/BLS）当时未取到，沿用既有数据 | 快照可用，但生成时美国一侧取数失败（哪一家会写明）；数据照常使用 |
| 本地快照已损坏（…），已改用内置数据 | 上次下载的快照文件坏了——启动时忽略它，联网成功后自愈 |
| 用户数据第 N 行格式不对，已忽略 | 手工补录文件里有坏行——好行不受影响 |

失败与降级类状态行用暖色显示（正常态为灰色说明色）。

## 重建与自测（开发者）

```bash
# 重建 exe（一条命令，Windows 自带 csc，零第三方依赖）
uv run --with openpyxl --with pywin32 python scripts/build_exe.py

# 仅改图标时才需要：从仓库根 观澜.png 重新生成 app/观澜.ico（需 Pillow；
# build_exe 只读现成 .ico，常规重建不带 Pillow）
uv run --with pillow python scripts/make_icon.py

# exe 离线自测（16 步：内置数据逐值、补录、显隐、窗口、自定义区间默认跟随、
# 程序集、无污染、一条命令重建等价、改名属性、文件属性版本号 1.1.0.0、exe 图标、
# 窗口图标（form_icon 指纹 = 观澜.ico 整文件，标题栏/任务栏/Alt+Tab §10）、
# 截图像素、几何、三段回归）
uv run --with openpyxl --with pywin32 python tests/exe_selftest.py

# exe 联网自测（18 步：127.0.0.1 模拟服务覆盖成功/退回/坏数据/超时/预算/
# 恢复内置/损坏自愈/全新目录首更/写不进去等 + 真实联网冒烟双态断言）
uv run --with openpyxl --with pywin32 python tests/exe_online_test.py

# 生成快照三件套（Actions 同一脚本；--check 只自检不写文件）
python scripts/build_snapshot.py --check

# 服务器端定时触发脚本的离线自测（纯标准库，不联网）
python ops/test_trigger_snapshot.py
```

## Excel 工作簿版本（并存交付物）

`观澜.xlsx`（无宏无外部链接）仍在仓库根目录：打开即看、
末尾追加数据后曲线与「最新读数」自动延伸（「数据」表一行一个月，只填有官方
新值的列）；`总览!C10` 选区间、第 14 行复选框控显隐。重建与三段自测：

```bash
uv run --with openpyxl --with pywin32 python scripts/build_workbook.py
uv run --with openpyxl --with pywin32 --with pillow python tests/run_all.py
```

（工作簿的详细用法与注意点见工作簿「说明」表。）

## 仓库结构（摘要）

```
dist/观澜.exe                     成品程序（单文件）
app/*.cs                       C# 5 / .NET 4.8 源码（零 NuGet；OnlineUpdate.cs 为联网更新）
scripts/build_exe.py           一条命令重建 exe
scripts/build_workbook.py      一条命令重建工作簿
scripts/build_snapshot.py      生成快照三件套（data.csv / meta.json / README.md）
scripts/fetch_cn_data.py 等    取数脚本（只写 data/raw；Actions 与本地共用）
.github/workflows/update-snapshot.yml  快照发布工作流（触发方式见 README「更新机制」）
ops/trigger_snapshot.py        服务器端定时触发脚本（cron 每 4 小时调用；说明见「更新机制」）
data/raw/*.csv                 四组月度数据（快照与 exe 内置数据同源同口径）
data/raw/_download/            取数原始下载留档（可追溯证据）
tests/exe_selftest.py          exe 离线自测
tests/exe_online_test.py       exe 联网自测（模拟服务 + 真实冒烟）
tests/run_all.py 等            工作簿三段自测（structure / data / com）
docs/                          需求（REQUIREMENTS）、口径（DATA_SOURCES_*）、设计（DESIGN）
```

> 私钥不落本机：快照发布用的部署密钥只存在于代码仓库的 Actions secrets，
> 快照仓库与 exe 里都没有任何账号或密钥。
