#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""美国宏观月度数据取数脚本（FRED -> 项目数据文件）。

用法（任意目录均可，一条命令重建三个数据文件）：
    python D:/code/cn-us-rates-cpi-chart/scripts/fetch_us_data.py

数据源（全部来自 FRED，圣路易斯联储；FRED 是二次分发，原始发布方见下）：
    FEDFUNDS  有效联邦基金利率，月度平均（%）。原始发布：美联储理事会 H.15 /
              纽约联储（每日有效利率的月平均）
    CPIAUCSL  CPI-U 全项目指数，季调，1982-84=100。原始发布：美国劳工统计局 BLS
    CPIAUCSL&transformation=pc1  FRED 官方"一年前至今百分比变化"序列（仅交叉核对用）
    CPIAUCNS  CPI-U 全项目指数，未季调（仅交叉核对用）

注意：FRED fredgraph.csv 的单位转换参数是 transformation=pc1。
实测 units= 参数会被静默忽略（返回未转换的原序列），不要用 units=。

产出（相对项目根目录）：
    data/raw/us_fedfunds_monthly.csv  表头 date,rate   1989-01 起
    data/raw/us_cpi_index_sa.csv      表头 date,index  1989-01 起
    data/raw/us_cpi_yoy.csv           表头 date,yoy    1990-01 起（4 位小数）
    data/raw/_download/               原始下载文件（原样字节保存，供追溯）

已知数据缺口（如实保留，绝不插值/估算）：
    CPIAUCSL/CPIAUCNS 的 2025-10 缺失——BLS 因 2025 年 10 月拨款中断（政府停摆）
    未采集当月价格数据，官方即为缺口（2026-10 CPI 新闻稿与 BLS API 脚注均明确说明）。
    影响：指数文件无 2025-10 行；同比文件无 2025-10 行（缺当月值）和 2026-10 行
    （缺 12 个月前基期），即同比序列止于 2026-09。若未来出现新缺口，脚本会报错
    停止，需人工核实官方说明后再把该月加入 KNOWN_CPI_GAPS。
"""

import csv
import io
import sys
import time
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

START = "1989-01"        # 利率与指数的起始月
YOY_START = "1990-01"    # 同比的起始月（需要前 12 个月作基期）
KNOWN_CPI_GAPS = {"2025-10"}  # 允许的 CPI 缺失月（BLS 2025 拨款中断），新缺口需人工确认

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
DL = RAW / "_download"

UA = {"User-Agent": "Mozilla/5.0 (compatible; cn-us-rates-cpi-chart/1.0)"}

DOWNLOADS = [
    # (原始文件名, 下载 URL, 是否核心序列——失败即终止)
    ("FEDFUNDS.csv",
     "https://fred.stlouisfed.org/graph/fredgraph.csv?id=FEDFUNDS", True),
    ("CPIAUCSL.csv",
     "https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCSL", True),
    ("CPIAUCSL_pc1.csv",
     "https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCSL&transformation=pc1", False),
    ("CPIAUCNS.csv",
     "https://fred.stlouisfed.org/graph/fredgraph.csv?id=CPIAUCNS", False),
]


def fetch(url: str) -> bytes:
    """下载 URL 内容。默认走系统代理设置；失败自动改直连，再失败重试一次默认方式。"""
    last_exc = None
    for direct in (False, True, False):
        try:
            if direct:
                opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
            else:
                opener = urllib.request.build_opener()
            req = urllib.request.Request(url, headers=UA)
            with opener.open(req, timeout=120) as resp:
                data = resp.read()
            if data:
                return data
            last_exc = RuntimeError("empty response body")
        except Exception as exc:  # noqa: BLE001
            last_exc = exc
        time.sleep(2)
    raise RuntimeError(f"download failed: {url} ({last_exc})")


def parse_fred_csv(data: bytes) -> tuple[str, list[tuple[str, str]]]:
    """解析 FRED fredgraph.csv -> (表头, [(YYYY-MM, 原值字符串)])。

    FRED 缺失观测为空串（2026 年后的格式）或 "."（旧格式），两种都按缺失跳过。
    """
    reader = csv.reader(io.StringIO(data.decode("utf-8-sig")))
    first = next(reader, None) or []
    header = ",".join(first)
    rows = []
    for row in reader:
        if len(row) < 2:
            continue
        ym, val = row[0].strip()[:7], row[1].strip()
        if len(ym) == 7 and val not in ("", "."):
            rows.append((ym, val))
    return header, rows


def ym_shift(ym: str, months: int) -> str:
    """月份加减：'1990-01' 平移 N 个月。"""
    y, m = int(ym[:4]), int(ym[5:7])
    i = y * 12 + (m - 1) + months
    return f"{i // 12:04d}-{i % 12 + 1:02d}"


def month_seq(start: str, end: str) -> list[str]:
    """从 start 到 end（含）的连续月份列表。"""
    seq, cur = [], start
    while cur <= end:
        seq.append(cur)
        cur = ym_shift(cur, 1)
    return seq


def require_no_unexpected_gaps(name: str, rows: list[tuple[str, str]],
                               allowed: set[str]) -> list[str]:
    """校验月度连续性，返回缺失月列表；出现未知缺口即退出，绝不静默补数。"""
    have = {ym for ym, _ in rows}
    missing = [m for m in month_seq(rows[0][0], rows[-1][0]) if m not in have]
    unexpected = [m for m in missing if m not in allowed]
    if unexpected:
        sys.exit(
            f"[FATAL] {name} 出现未知缺失月份 {unexpected}。\n"
            f"        目前允许的已知缺口：{sorted(allowed) or '无'}。\n"
            f"        请先核查 FRED / BLS 官方说明，确认确属官方缺口后，"
            f"把该月加入脚本常量 KNOWN_CPI_GAPS 再重跑；不要用估计值补数。"
        )
    return missing


def write_csv(path: Path, header: str, rows: list[tuple[str, str]]) -> None:
    """UTF-8 无 BOM、LF 换行、日期一律 YYYY-MM-01。值保持 FRED 原样字符串。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as fh:
        fh.write(header + "\n")
        for ym, val in rows:
            fh.write(f"{ym}-01,{val}\n")


def main() -> None:
    bj = datetime.now(timezone(timedelta(hours=8)))
    print(f"== 美国数据取数开始（北京时间 {bj:%Y-%m-%d %H:%M:%S}）==")
    DL.mkdir(parents=True, exist_ok=True)
    RAW.mkdir(parents=True, exist_ok=True)

    raw: dict[str, list[tuple[str, str]]] = {}
    headers: dict[str, str] = {}
    for fname, url, core in DOWNLOADS:
        try:
            data = fetch(url)
        except Exception as exc:  # noqa: BLE001
            if core:
                sys.exit(f"[FATAL] 核心序列 {fname} 下载失败：{exc}")
            print(f"[WARN] 交叉核对序列 {fname} 下载失败（忽略）：{exc}")
            continue
        (DL / fname).write_bytes(data)  # 原样字节保存，供追溯
        headers[fname], raw[fname] = parse_fred_csv(data)
        print(f"下载 {fname:<18} {len(data):>7} bytes  {len(raw[fname]):>4} 个观测  "
              f"{raw[fname][0][0]} ~ {raw[fname][-1][0]}")

    # ---- 1) 有效联邦基金利率（月度平均，%）----
    ff = [(ym, v) for ym, v in raw["FEDFUNDS.csv"] if ym >= START]
    missing = require_no_unexpected_gaps("FEDFUNDS", ff, set())
    if missing:
        print(f"[WARN] FEDFUNDS 缺失月份：{missing}")
    write_csv(RAW / "us_fedfunds_monthly.csv", "date,rate", ff)
    print(f"写出 data/raw/us_fedfunds_monthly.csv ：{len(ff)} 行，{ff[0][0]} ~ {ff[-1][0]}")

    # ---- 2) CPI-U 全项目季调指数 ----
    cpi = [(ym, v) for ym, v in raw["CPIAUCSL.csv"] if ym >= START]
    missing = require_no_unexpected_gaps("CPIAUCSL", cpi, KNOWN_CPI_GAPS)
    print(f"CPIAUCSL 缺失月（已知官方缺口，如实保留）：{missing or '无'}")
    write_csv(RAW / "us_cpi_index_sa.csv", "date,index", cpi)
    print(f"写出 data/raw/us_cpi_index_sa.csv ：{len(cpi)} 行，{cpi[0][0]} ~ {cpi[-1][0]}")

    # ---- 3) CPI 同比（由上一文件指数计算）----
    idx = {ym: float(v) for ym, v in cpi}
    yoy: list[tuple[str, str]] = []
    skipped: list[str] = []
    for ym in month_seq(YOY_START, cpi[-1][0]):
        base = ym_shift(ym, -12)
        if ym in idx and base in idx:
            yoy.append((ym, f"{(idx[ym] / idx[base] - 1) * 100:.4f}"))
        else:
            skipped.append(ym)
    write_csv(RAW / "us_cpi_yoy.csv", "date,yoy", yoy)
    print(f"写出 data/raw/us_cpi_yoy.csv ：{len(yoy)} 行，{yoy[0][0]} ~ {yoy[-1][0]}，"
          f"缺行月份 {skipped or '无'}")

    # ---- 4) 内联交叉核对：自算同比 vs FRED 官方 pc1 序列 ----
    if "CPIAUCSL_pc1.csv" in raw:
        if "CPIAUCSL_PC1" not in headers["CPIAUCSL_pc1.csv"]:
            print(f"[WARN] pc1 转换未生效（表头为 {headers['CPIAUCSL_pc1.csv']!r}），"
                  f"跳过同比交叉核对")
        else:
            pc1 = {ym: float(v) for ym, v in raw["CPIAUCSL_pc1.csv"]}
            diffs = []
            for ym, _ in yoy:
                if ym in pc1:
                    mine = (idx[ym] / idx[ym_shift(ym, -12)] - 1) * 100
                    diffs.append((abs(mine - pc1[ym]), ym, mine, pc1[ym]))
            if diffs:
                dmax, ym, mine, theirs = max(diffs)
                print(f"交叉核对：自算同比 vs FRED pc1 —— 覆盖 {len(diffs)} 个月，"
                      f"最大绝对差 {dmax:.6f} 个百分点"
                      f"（{ym}：自算 {mine:.5f} / FRED {theirs:.5f}）")

    print("== 完成：data/raw/ 下三个数据文件已重建 ==")


if __name__ == "__main__":
    main()
