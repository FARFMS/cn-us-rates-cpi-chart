# 中美利率与 CPI 四曲线（Excel 工作簿）

一个无宏、无外部链接的 `.xlsx`：1990-01 至今中国利率 / 中国 CPI 同比 / 美国联邦
基金利率 / 美国 CPI 同比四组月度数据 + 一张以时间为横轴的四曲线总览图。
末尾追加新数据后，曲线与「最新读数」自动延伸——不需要任何操作。

作者：王洪峰 <wanghongfeng@mozihealthcare.cn>

## 怎么用（三步）

1. **看**：打开 `中美利率与CPI四曲线.xlsx`，首屏就是全跨度四曲线 + 四个最新读数。
   横轴为日期轴，刻度标签随区间自动疏密（全跨度约 3 年一格、近 1 年逐月）。
   鼠标悬停曲线上的点，会弹出系列名、月份和数值。注意：这个提示由 Excel 的
   **应用级**设置控制，不随工作簿文件走——对应「文件 → 选项 → 高级」里「图表」
   分区的两个勾选框（英文版为 Show chart element names on hover 与
   Show data point values on hover）。本机构建/验证时它们均为开启（经 COM 读
   `Application.ShowChartTipNames` / `ShowChartTipValues`）；若你的 Excel 关掉了，
   悬停就不会有提示。
2. **缩**：`总览!C10` 下拉选区间（近 1 年 / 3 年 / 5 年 / 10 年 / 2000 年以来 /
   全部）；选「自定义」后改 `E10`（起）`G10`（止）两个日期，图表坐标轴立即跟随。
   第 14 行的四个复选框逐条控制曲线显隐。
3. **加数据**：见下节。

## 怎么加新数据

1. 打开「数据」表。表头自 A1 起为：`月份 | 中国利率(%) | 中国CPI同比(%) | 美国联邦基金利率(%) | 美国CPI同比(%)`（数据从第 2 行起，一行一个月）。
2. 找到最后一个有数值的行（如第 443 行 = 2026-10），在**下一行**（第 444 行）：
   - `A444` 填下一个月的 1 日（如 `2026-11-01`，真日期，显示 `2026-11`）；
   - `B444` / `D444` 填利率（两位小数），`C444` / `E444` 填 CPI 同比（一到两位小数）；
   - 只填有官方新值的列，还没有的留空（空格=断线，不会画成 0）。
   - 列格式已预置到第 2500 行：直接填数字即按列口径显示（填 3 显示「3.0」）。
3. 回到「总览」：四条曲线、「最新读数」、区间范围**立即**更新。没有任何按钮、
   没有宏、没有外部链接。填错了把该行清空即可恢复。

> 口径与来源（含中国 CPI 1990-01~1997-12 的 IMF 推算段说明）见工作簿「说明」表
> 与 `docs/REQUIREMENTS.md`、`docs/DATA_SOURCES_CN.md`、`docs/DATA_SOURCES_US.md`。

## 怎么重建（从 data/raw 一条命令）

```bash
uv run --with openpyxl --with pywin32 python scripts/build_workbook.py
# 或指定数据目录 / 输出路径（开发用）
uv run --with openpyxl --with pywin32 python scripts/build_workbook.py \
    --data-dir <数据目录> --out <输出.xlsx>
```

- 需要 Windows + Excel（COM 建图）。**重建时 Excel 窗口会短暂弹出**，属预期
  （图表渲染布局需要可见窗口），结束自动关闭。
- 产物：`中美利率与CPI四曲线.xlsx`（总览 / 数据 / 说明 / 计算（隐藏）四表）。
- 输入契约：`data/raw/` 下四个 CSV（UTF-8 无 BOM，日期 `YYYY-MM-DD` 记当月 1 日），
  中国利率为变化点表（按月展开为「当月最后一个自然日时生效的值」）。

## 自测

```bash
uv run --with openpyxl --with pywin32 --with pillow python tests/run_all.py
```

依次跑三段并汇总 PASS：

| 脚本 | 检查 |
| --- | --- |
| `tests/verify_structure.py` | V1 结构：表序/维度/图表数、无 vbaProject、无 externalLinks、5 个定义名称、冻结表头、数据验证 |
| `tests/verify_data.py` | V2 数据：逐行与四个 CSV 比对（行数、缺月位置、抽样值、数字格式、真日期、最新读数一致性） |
| `tests/verify_com.py` | V3–V6 交互（真实 Excel）：追加一行→曲线/读数自动延伸；改区间→坐标轴边界跟随；切开关→系列点数变化；导出 PNG 做四色像素核对；原文件哈希前后不变 |

## 仓库结构

```
中美利率与CPI四曲线.xlsx   成品工作簿
scripts/build_workbook.py  一条命令重建（openpyxl 建表 → COM 建图 → Excel 原生保存）
scripts/fetch_us_data.py   美国数据取数（FRED FEDFUNDS / CPIAUCSL）
scripts/fetch_cn_data.py   中国数据取数（人民银行 LPR 公告、国家统计局月度库、IMF IFS）
data/raw/*.csv             四组月度数据（来源见 docs/DATA_SOURCES_*.md）
data/raw/_download/        取数时的原始下载留档（50 件，可追溯证据）
docs/REQUIREMENTS.md       需求与验收标准（A1–A8 假设、R1–R9）
docs/DATA_SOURCES_CN.md    中国数据口径、来源机构与 URL
docs/DATA_SOURCES_US.md    美国数据口径、来源机构与 URL
docs/DESIGN.md             视觉设计取值与理由
tests/                     可重跑自检（如上表）
```
