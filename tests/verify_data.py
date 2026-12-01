#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
verify_data.py — V2 数据自检：工作簿「数据」表逐行与 data/raw 四个 CSV 比对。

用法:
    uv run --with openpyxl python tests/verify_data.py [工作簿路径] [--data-dir 目录]

比对内容：行数（月份全集）、逐月连续、每列非空值/缺值位置、抽样值（首/末/每 12 行）、
数字格式（利率 0.00、CPI 0.0#）、月份列为真日期。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import datetime as dt
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
sys.path.insert(0, os.path.join(PROJ, "scripts"))
import build_workbook as bw  # noqa: E402  复用构建的数据读取逻辑，避免两套口径

COLS = {"cn_rate": 2, "cn_cpi": 3, "us_ff": 4, "us_cpi": 5}
KEYS = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
RATE_COLS = {"cn_rate", "us_ff"}  # 利率两位小数；CPI 一到两位


def main() -> int:
    args = sys.argv[1:]
    wb_path = None
    data_dir = os.path.join(PROJ, "data", "raw")
    i = 0
    while i < len(args):
        if args[i] == "--data-dir":
            data_dir = args[i + 1]
            i += 2
        else:
            wb_path = args[i]
            i += 1
    wb_path = os.path.abspath(wb_path or os.path.join(PROJ, "中美利率与CPI四曲线.xlsx"))

    exp = bw.load_all(data_dir)  # 从 CSV 重建期望表
    months: list[dt.date] = exp["months"]

    from openpyxl import load_workbook

    wb = load_workbook(wb_path, data_only=True)  # 读 Excel 保存后的缓存值
    wbv = load_workbook(wb_path)  # 读格式
    ws = wb["数据"]
    wsv = wbv["数据"]

    rep: dict[str, object] = {"workbook": wb_path, "csv_dir": data_dir}
    ok = True

    # ---- 行数与月份序列
    ws_months: list[dt.date] = []
    r = 2
    while ws.cell(r, 1).value is not None:
        v = ws.cell(r, 1).value
        ws_months.append(v.date() if isinstance(v, dt.datetime) else v)
        r += 1
    rep["csv_months"] = len(months)
    rep["workbook_rows"] = len(ws_months)
    rep["rows_match"] = ws_months == months
    if ws_months != months:
        ok = False
        n = min(len(ws_months), len(months))
        for k in range(n):
            if ws_months[k] != months[k]:
                rep["first_diff"] = f"row {k + 2}: sheet {ws_months[k]} vs csv {months[k]}"
                break

    # ---- 逐行值比对
    per: dict[str, dict] = {}
    n = min(len(ws_months), len(months))
    for key in KEYS:
        mism = 0
        first_bad = None
        nonblank_sheet = 0
        nonblank_csv = sum(1 for v in exp[key] if v is not None)
        for k in range(n):
            sv = ws.cell(k + 2, COLS[key]).value
            if sv is not None:
                nonblank_sheet += 1
            if sv is None and exp[key][k] is None:
                continue
            if sv is None or exp[key][k] is None or abs(float(sv) - exp[key][k]) > 1e-9:
                mism += 1
                if first_bad is None:
                    first_bad = f"row {k + 2} ({months[k]}): sheet {sv} vs csv {exp[key][k]}"
        per[key] = {
            "nonblank_sheet": nonblank_sheet,
            "nonblank_csv": nonblank_csv,
            "mismatches": mism,
            "first_bad": first_bad,
            "last_value": ws.cell(n + 1, COLS[key]).value,
        }
        ok = ok and mism == 0 and nonblank_sheet == nonblank_csv
    rep["series"] = per

    # ---- 缺值位置一致性（缺值月份列表逐月相等）
    miss_pos = {}
    for key in KEYS:
        sheet_miss = [months[k].isoformat()[:7] for k in range(n) if ws.cell(k + 2, COLS[key]).value is None]
        csv_miss = [months[k].isoformat()[:7] for k in range(n) if exp[key][k] is None]
        miss_pos[key] = {"sheet": sheet_miss, "csv": csv_miss, "match": sheet_miss == csv_miss}
        ok = ok and sheet_miss == csv_miss
    rep["missing_positions"] = miss_pos

    # ---- 抽样值（首/末/每 12 行）
    sample = {}
    for key in KEYS:
        vals = []
        for k in list(range(0, n, 12)) + [n - 1]:
            vals.append([months[k].isoformat()[:7], ws.cell(k + 2, COLS[key]).value])
        sample[key] = vals
    rep["samples"] = sample

    # ---- 格式：月份列为真日期 + 数值格式
    fmt = {}
    date_ok = all(isinstance(ws.cell(k + 2, 1).value, (dt.date, dt.datetime)) for k in range(min(n, 5)))
    for key in KEYS:
        c = wsv.cell(2, COLS[key])
        fmt[key] = c.number_format
        want = "0.00" if key in RATE_COLS else "0.0#"
        ok = ok and c.number_format == want
    fmt["date_col"] = wsv.cell(2, 1).number_format
    ok = ok and "yyyy" in wsv.cell(2, 1).number_format and date_ok
    rep["formats"] = fmt

    # ---- 最新读数（公式缓存值）与数据表末行一致
    wsV = wb["总览"]
    readings = {}
    for col, key in ((2, "cn_rate"), (4, "cn_cpi"), (6, "us_ff"), (8, "us_cpi")):
        v = wsV.cell(6, col).value
        last = next((exp[key][k] for k in range(n - 1, -1, -1) if exp[key][k] is not None), None)
        readings[key] = {"cell": v, "csv_last": last}
        ok = ok and v is not None and last is not None and abs(float(v) - last) < 1e-9
    rep["latest_readings"] = readings

    rep["PASS"] = ok
    print(json.dumps(rep, ensure_ascii=False, indent=1, default=str))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
