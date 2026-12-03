#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""build_snapshot.py — 从 data/raw 生成公共快照仓库（FARFMS/cn-us-rates-cpi-data）的三件套。

产物（写到 --out-dir，GitHub Actions 用 $RUNNER_TEMP/snapshot）：
    data.csv    与 data/merged/builtin.csv 完全同一格式（表头 month,cn_rate,cn_cpi,
                us_ff,us_cpi；UTF-8 无 BOM；LF；1990-01 起全量月度行）——复用
                scripts/build_workbook.py 的 load_all 展开口径，与 exe 内置数据同源。
    meta.json   键序固定（schema / generated_at / source_commit / rows / last_month /
                data_sha256 / fetch / notes），UTF-8 带缩进，便于 diff。
    README.md   面向公众：四个系列的口径与来源、更新机制、数据截至月份；
                不放代码、不放任何账号或密钥、不写内部路径。

取数状态：读环境变量 CN_FETCH_OK / US_FETCH_OK（GitHub Actions 步骤写入 $GITHUB_ENV；
本机直接运行时缺省视为 True）。已知数据缺口（notes）从数据本身推导：各系列的内部
缺月 + “上年基数缺失”的连锁空月。

用法（在仓库根目录）：
    python scripts/build_snapshot.py --out-dir <目录> \
        [--source-commit <40位sha>] [--generated-at <ISO8601UTC>] [--data-dir <data/raw>]
    python scripts/build_snapshot.py --check        # 自检：内存中生成并逐项校验，不写文件

只用标准库。发布规则（data.csv 或 README.md 内容有变化才提交推送）由
.github/workflows/update-snapshot.yml 实施，本脚本只负责生成与校验。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import build_workbook as bw  # noqa: E402  与工作簿/exe 同一套数据展开口径

SERIES_KEYS = ["cn_rate", "cn_cpi", "us_ff", "us_cpi"]
SERIES_LABELS = {
    "cn_rate": "中国利率",
    "cn_cpi": "中国CPI同比",
    "us_ff": "美国联邦基金利率",
    "us_cpi": "美国CPI同比",
}
HEADER = "month,cn_rate,cn_cpi,us_ff,us_cpi"
META_KEYS = ["schema", "generated_at", "source_commit", "rows",
             "last_month", "data_sha256", "fetch", "notes"]
NOTES_HINT = "数据缺口说明由 build_snapshot.py 从数据推导（内部缺月与基数连锁缺月）"

README_TMPL = """# 中美利率与 CPI 数据快照（月度）

本仓库只存放自动更新的数据快照与来源说明，不含代码、账号或密钥。
供「观澜」程序（原名《中美利率与CPI四曲线》）经 jsDelivr CDN 读取。

## data.csv（约 1990-01 起的全量月度历史）

表头 `month,cn_rate,cn_cpi,us_ff,us_cpi`；一行一个月；数值为空表示该月官方尚未发布。

| 列 | 系列 | 口径与来源 |
|---|---|---|
| month | 月份 | YYYY-MM，1990-01 起 |
| cn_rate | 中国利率（%） | 一年期贷款基准利率；2019-08 起 1 年期 LPR（贷款市场报价利率）。取每月最后一个自然日生效的值。来源：中国人民银行、全国银行间同业拆借中心（中国货币网） |
| cn_cpi | 中国CPI同比（%） | 月度同比。1998 年起取国家统计局月度数据库“上年同月=100”（1 月亦有值）；1990-01 至 1997-12 国家统计局线上月度库无值，取 IMF（IFS 血统）月度同比（推算值，与官方值不同源） |
| us_ff | 美国联邦基金利率（%） | 有效联邦基金利率（EFFR）的月度均值。来源：纽约联储 / FRED（代码 FEDFUNDS） |
| us_cpi | 美国CPI同比（%） | CPIAUCSL（城市消费者、季调）指数计算的 12 个月同比。来源：美国劳工统计局（BLS） |

## meta.json

每次生成时写入：生成时间（UTC）、来源代码提交号、行数、数据截至月份、
data.csv 的 sha256、各来源取数状态（fetch.cn_ok / fetch.us_ok）与已知数据缺口（notes）。
引用方应校验 data_sha256 与实际文件一致后再使用。

## 更新机制

由（私有的）代码仓库的 Actions 工作流 update-snapshot 取数与比对：data.csv 或
本 README 内容发生变化时才提交并推送到本仓库（meta.json 随提交一并更新），
无变化不产生新提交。官方发布后通常 4–5 小时内进入本快照，以 Actions 实际
运行为准，不承诺准点。

## 引用方式

按提交号经 jsDelivr CDN 引用（立即生效、响应带 immutable 缓存头）：

    https://cdn.jsdelivr.net/gh/FARFMS/cn-us-rates-cpi-data@<提交号>/data.csv

数据截至月份以 meta.json 的 last_month 为准（当前为 {last_month}）。
"""


def env_flag(name: str) -> bool:
    v = os.environ.get(name)
    if v is None or v.strip() == "":
        return True
    return v.strip().lower() not in ("0", "false", "no", "off")


def now_utc_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def build_data(data_dir: str):
    """与 build_exe.gen_snapshot 同一写法，保证与 data/merged/builtin.csv 逐字节同格式。"""
    data = bw.load_all(data_dir)
    months = data["months"]
    lines = [HEADER]
    for i, m in enumerate(months):
        cells = []
        for k in SERIES_KEYS:
            v = data[k][i]
            cells.append("" if v is None else repr(v))
        lines.append(m.isoformat()[:7] + "," + ",".join(cells))
    csv_bytes = ("\n".join(lines) + "\n").encode("utf-8")
    ym = [m.isoformat()[:7] for m in months]
    series = {k: data[k] for k in SERIES_KEYS}
    return csv_bytes, ym, series


def derive_notes(ym: list, series: dict) -> list:
    """从数据推导已知缺口：各系列内部缺月（首末有值之间的空值）与
    “上年同月基数缺失”造成的连锁空月；末尾尚未发布的月份各报一行。"""
    notes = []
    for key in SERIES_KEYS:
        label = SERIES_LABELS[key]
        vals = series[key]
        first = next((i for i, v in enumerate(vals) if v is not None), None)
        last = next((i for i in range(len(vals) - 1, -1, -1) if vals[i] is not None), None)
        if first is None or last is None:
            notes.append("「%s」全系列无数据" % label)
            continue
        for i in range(first + 1, last):
            if vals[i] is None:
                notes.append("「%s」%s 缺值（官方未发布）" % (label, ym[i]))
        tail = list(range(last + 1, len(vals)))
        for i in tail:
            base = i - 12
            if base >= 0 and vals[base] is None:
                notes.append("「%s」%s 为空：上年同月基数缺失" % (label, ym[i]))
        if tail:
            notes.append("「%s」最新值止于 %s（其后月份尚未发布）" % (label, ym[last]))
    return notes


def build_meta(csv_bytes: bytes, ym: list, series: dict, source_commit: str,
               generated_at: str, cn_ok: bool, us_ok: bool) -> dict:
    meta = {
        "schema": 1,
        "generated_at": generated_at,
        "source_commit": source_commit,
        "rows": len(ym),
        "last_month": ym[-1],
        "data_sha256": hashlib.sha256(csv_bytes).hexdigest(),
        "fetch": {"cn_ok": bool(cn_ok), "us_ok": bool(us_ok)},
        "notes": derive_notes(ym, series),
    }
    return meta


def validate(csv_bytes: bytes, ym: list, series: dict, meta: dict) -> list:
    """--check 与 --out-dir 共用的逐项校验（与 exe 端 SnapshotCsv/OnlineMeta 同一套口径）。"""
    problems = []
    text = csv_bytes.decode("utf-8")
    if text.startswith("\ufeff"):
        problems.append("data.csv 带 BOM")
    if "\r" in text:
        problems.append("data.csv 应为 LF 换行")
    lines = text.rstrip("\n").split("\n")
    if lines[0] != HEADER:
        problems.append("表头不一致: %r" % lines[0])
    if len(lines) - 1 != len(ym):
        problems.append("行数 %d != 月份数 %d" % (len(lines) - 1, len(ym)))
    prev = ""
    for i, ln in enumerate(lines[1:]):
        p = ln.split(",")
        if len(p) != 5:
            problems.append("第 %d 行应为 5 列，实际 %d" % (i + 2, len(p)))
            continue
        m = p[0]
        if len(m) != 7 or m[4] != "-" or not m.replace("-", "").isdigit():
            problems.append("第 %d 行月份非 YYYY-MM: %r" % (i + 2, m))
        if m <= prev:
            problems.append("第 %d 行月份非严格递增: %r 之后 %r" % (i + 2, prev, m))
        prev = m
        for c in p[1:]:
            if c == "":
                continue
            try:
                v = float(c)
                if v != v or v in (float("inf"), float("-inf")):
                    problems.append("第 %d 行数值非有限数: %r" % (i + 2, c))
            except ValueError:
                problems.append("第 %d 行数值不可解析: %r" % (i + 2, c))
    if len(lines) - 1 < 2:
        problems.append("数据行数不足 2")
    if meta["rows"] != len(lines) - 1:
        problems.append("meta.rows=%s 与实际行数 %d 不一致" % (meta["rows"], len(lines) - 1))
    if meta["last_month"] != lines[-1].split(",")[0]:
        problems.append("meta.last_month=%r 与 data.csv 末行 %r 不一致"
                        % (meta["last_month"], lines[-1].split(",")[0]))
    if meta["data_sha256"] != hashlib.sha256(csv_bytes).hexdigest():
        problems.append("meta.data_sha256 与 data.csv 实际 sha256 不一致")
    if list(meta.keys()) != META_KEYS:
        problems.append("meta.json 键序应为 %s，实际 %s" % (META_KEYS, list(meta.keys())))
    if not isinstance(meta["fetch"], dict) or set(meta["fetch"]) != {"cn_ok", "us_ok"}:
        problems.append("meta.fetch 应只含 cn_ok / us_ok")
    if not (isinstance(meta["notes"], list) and all(isinstance(n, str) for n in meta["notes"])):
        problems.append("meta.notes 应为字符串数组")
    return problems


def compare_builtin(csv_bytes: bytes) -> dict:
    """data.csv 与 data/merged/builtin.csv 的逐字节比对（信息性：fetch 更新过 data/raw
    而 builtin.csv 尚未重建时不同属正常，由重建命令对齐）。"""
    path = os.path.join(PROJ, "data", "merged", "builtin.csv")
    if not os.path.exists(path):
        return {"exists": False}
    with open(path, "rb") as f:
        ref = f.read()
    return {"exists": True, "identical": ref == csv_bytes,
            "builtin_sha256": hashlib.sha256(ref).hexdigest(),
            "data_sha256": hashlib.sha256(csv_bytes).hexdigest()}


def main() -> int:
    ap = argparse.ArgumentParser(description="生成公共数据快照仓库的三件套（data.csv/meta.json/README.md）")
    ap.add_argument("--data-dir", default=os.path.join(PROJ, "data", "raw"))
    ap.add_argument("--out-dir", help="产物输出目录（--check 时忽略）")
    ap.add_argument("--source-commit", default=os.environ.get("CNUS_SOURCE_COMMIT", "unknown"),
                    help="来源代码仓库提交号（GitHub Actions 传 $GITHUB_SHA）")
    ap.add_argument("--generated-at", default=None, help="生成时间（ISO 8601 UTC；缺省为当前时刻）")
    ap.add_argument("--check", action="store_true", help="自检：内存中生成并逐项校验，不写任何文件")
    args = ap.parse_args()

    if not args.check and not args.out_dir:
        ap.error("需要 --out-dir（或用 --check 只自检）")

    generated_at = args.generated_at or now_utc_iso()
    csv_bytes, ym, series = build_data(args.data_dir)
    meta = build_meta(csv_bytes, ym, series, args.source_commit, generated_at,
                      env_flag("CN_FETCH_OK"), env_flag("US_FETCH_OK"))
    problems = validate(csv_bytes, ym, series, meta)
    meta_bytes = (json.dumps(meta, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
    readme = README_TMPL.format(last_month=meta["last_month"])
    report = {
        "data_dir": os.path.abspath(args.data_dir),
        "rows": meta["rows"],
        "last_month": meta["last_month"],
        "generated_at": generated_at,
        "source_commit": args.source_commit,
        "data_sha256": meta["data_sha256"],
        "fetch": meta["fetch"],
        "notes": meta["notes"],
        "notes_count": len(meta["notes"]),
        "problems": problems,
        "builtin_compare": compare_builtin(csv_bytes),
    }

    if args.check:
        report["mode"] = "check"
        report["PASS"] = not problems
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 0 if not problems else 1

    if problems:
        print(json.dumps(report, ensure_ascii=False, indent=1))
        sys.exit("[build_snapshot] 校验未通过，不写产物（见上方 problems）")

    os.makedirs(args.out_dir, exist_ok=True)
    out_data = os.path.join(args.out_dir, "data.csv")
    out_meta = os.path.join(args.out_dir, "meta.json")
    out_readme = os.path.join(args.out_dir, "README.md")
    with open(out_data, "wb") as f:
        f.write(csv_bytes)
    with open(out_meta, "wb") as f:
        f.write(meta_bytes)
    with open(out_readme, "w", encoding="utf-8", newline="\n") as f:
        f.write(readme)
    report["mode"] = "build"
    report["out"] = {
        "data.csv": {"bytes": len(csv_bytes), "sha256": meta["data_sha256"]},
        "meta.json": {"bytes": len(meta_bytes)},
        "README.md": {"bytes": len(readme.encode("utf-8"))},
    }
    report["PASS"] = True
    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
