#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""build_snapshot.py — 从 data/raw 生成公共快照仓库（FARFMS/cn-us-rates-cpi-data）的文件。

产物（写到 --out-dir，GitHub Actions 用 $RUNNER_TEMP/snapshot）：
    data.csv    与 data/merged/builtin.csv 完全同一格式（表头 month,cn_rate,cn_cpi,
                us_ff,us_cpi；UTF-8 无 BOM；LF；1990-01 起全量月度行）——复用
                scripts/build_workbook.py 的 load_all 展开口径，与 exe 内置数据同源。
    meta.json   键序固定（schema / generated_at / source_commit / rows / last_month /
                data_sha256 / fetch / notes），UTF-8 带缩进，便于 diff。
    README.md   面向公众：四个系列的口径与来源、更新机制、数据截至月份；
                不放代码、不放任何账号或密钥、不写内部路径。
    sz_index_daily.csv  深证成指（399001）日线（表头 date,close，1991-04-03 起，
                日期升序，收盘 4 位小数字面量），与 data/raw/sz_index_399001_daily.csv
                同内容（REQUIREMENTS §11 S1）。
    sz_meta.json 指数文件的状态（ok / source / fetched_at / rows / first_date /
                last_date / data_sha256 / note，键序固定）。

**data.csv 与 meta.json 的生成逻辑一字节不变（旧版 exe 在用）**：指数两件套由
独立的 build_sz_section 生成，任何失败都不影响三件套的产出与校验结果。

指数策略（§11 S2，详见 docs/DATA_SOURCES_SZ.md）：
    主源成功且校验通过 → 全量覆盖（主源数据滞后于已发布版时只追加其后官方交易日，
    防回退；主源结果行数少于上一版已发布文件时视为疑似中段截断，弃用本次主源结果、
    按主源失败走备源/沿用逻辑）；主源失败 → 备源东方财富与上一版已发布内容（快照
    仓库，raw/jsDelivr）最近 30 个重叠交易日比对（差 ≤ 0.01 视为同口径），只追加其后
    新交易日；主源与备源的当日行都过同一道北京时间 15:05 收盘闸门（盘中值不是
    收盘价；当前时刻经 sz_now_beijing()，可用环境变量 SZ_NOW_BJ 覆写以离线验证）；
    都失败 → 沿用上一版内容，sz_meta.json 标 ok=false 并写明原因。取数状态读环境
    变量 SZ_FETCH_OK（Actions 步骤写入 $GITHUB_ENV；本机直接运行时缺省视为 True，
    与 CN/US 同一套约定）。

取数状态：读环境变量 CN_FETCH_OK / US_FETCH_OK（GitHub Actions 步骤写入 $GITHUB_ENV；
本机直接运行时缺省视为 True）。已知数据缺口（notes）从数据本身推导：各系列的内部
缺月 + “上年基数缺失”的连锁空月。

用法（在仓库根目录）：
    python scripts/build_snapshot.py --out-dir <目录> \
        [--source-commit <40位sha>] [--generated-at <ISO8601UTC>] [--data-dir <data/raw>]
    python scripts/build_snapshot.py --check        # 自检：内存中生成并逐项校验，不写文件

测试钩子（环境变量，默认不设即真实地址/真实时刻）：SZ_FETCH_OK=0 模拟主源失败；
SZ_PREV_CSV_URL / SZ_PREV_META_URL 指向本地 file:// 用以模拟「上一版已发布内容」；
SZ_EM_API 指向不可达地址模拟备源失败（见 scripts/fetch_sz_index.py）；
SZ_NOW_BJ=YYYY-MM-DDTHH:MM:SS 覆写「当前北京时间」（按北京时间解释），供离线
验证 15:05 收盘闸门的三种情况（当日盘中跳过 / 当日 15:05 起放行 / 过去日期不受影响）。

只用标准库。发布规则（data.csv / README.md / sz_index_daily.csv / sz_meta.json
任一内容变化才提交推送）由 .github/workflows/update-snapshot.yml 实施，本脚本只负责
生成与校验。sz_meta.json 的 fetched_at 在数据与上一版逐字节一致时沿用上一版的值，
避免时间戳每 4 小时刷新造成无意义提交。

作者: 王虹峰 <wanghongfeng@mozihealthcare.cn>
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import os
import sys
import urllib.error
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import build_workbook as bw  # noqa: E402  与工作簿/exe 同一套数据展开口径
import fetch_sz_index as fsz  # noqa: E402  深证成指取数与校验（纯标准库）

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

# ---------------------------------------------------------------------------
# 深证成指（399001）日线两件套（REQUIREMENTS §11 S1/S2；独立于上方三件套）
# ---------------------------------------------------------------------------
SZ_RAW_NAME = "sz_index_399001_daily.csv"     # data/raw 下的基准文件
SZ_SNAP_NAME = "sz_index_daily.csv"           # 快照仓库内的日线文件
SZ_META_NAME = "sz_meta.json"                 # 快照仓库内的指数状态文件
SZ_META_KEYS = ["schema", "ok", "source", "fetched_at", "rows",
                "first_date", "last_date", "data_sha256", "note"]
SNAPSHOT_REPO = "FARFMS/cn-us-rates-cpi-data"
# 上一版已发布内容：raw.githubusercontent 优先（即时反映 main 分支最新提交），
# jsDelivr 兜底（对分支引用有分钟级~小时级缓存，取不到最新时仅影响对账精度）。
SZ_PREV_CSV_URLS = [
    "https://raw.githubusercontent.com/%s/main/%s" % (SNAPSHOT_REPO, SZ_SNAP_NAME),
    "https://cdn.jsdelivr.net/gh/%s@main/%s" % (SNAPSHOT_REPO, SZ_SNAP_NAME),
]
SZ_PREV_META_URLS = [
    "https://raw.githubusercontent.com/%s/main/%s" % (SNAPSHOT_REPO, SZ_META_NAME),
    "https://cdn.jsdelivr.net/gh/%s@main/%s" % (SNAPSHOT_REPO, SZ_META_NAME),
]
SZ_OVERLAP_DAYS = 30        # 备源与上一版的重叠交易日比对窗口
SZ_TAIL_TOL = 0.01         # 同口径判定阈值（备源 2 位小数，官方 4 位）
SZ_CLOSE_TIME = dt.time(15, 5)   # 北京时间收盘后可得时点（盘中值不是收盘价）
SNAPSHOT_UA = "Mozilla/5.0 (compatible; guanlan-snapshot/1.0)"

SZ_SRC_MAIN = "国证指数（主源，全量）"
SZ_SRC_MAIN_LAG = "国证指数（主源，追加）"
SZ_SRC_EM = "东方财富（备源，尾部追加）"
SZ_SRC_PREV = "沿用上一版（未取到新数据）"
SZ_SRC_BUILTIN = "沿用内置基准（首次发布）"

README_SZ_APPEND = """

## sz_index_daily.csv 与 sz_meta.json（深证成指 399001 日线）

`date,close`，一个交易日一行，1991-04-03 起收盘为编制机构官方 4 位小数；主源
（国证指数）失败时备源东方财富只在尾部追加新交易日，均失败则沿用上一版并在
sz_meta.json 标 `ok=false` 与原因（fetched_at 为最近一次数据实际更新时间）。
"""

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


# ---------------------------------------------------------------------------
# 深证成指（399001）日线两件套：sz_index_daily.csv / sz_meta.json
# 独立生成；本节任何失败都不影响 data.csv / meta.json / README.md（旧版 exe 契约）。
# ---------------------------------------------------------------------------
def _sz_fetch_url(url, timeout=20):
    """取一个 URL。返回 (status, bytes)：'ok' / 'not_found' / 'error'。"""
    try:
        req = urllib.request.Request(url, headers={"User-Agent": SNAPSHOT_UA})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return "ok", r.read()
    except urllib.error.HTTPError as e:
        if e.code == 404:
            return "not_found", None
        return "error", None
    except FileNotFoundError:
        return "not_found", None     # file:// 不存在（本地测试模拟「尚未发布」）
    except urllib.error.URLError as e:
        # file:// 不存在时 urllib 会把 FileNotFoundError 包进 URLError.reason
        if isinstance(getattr(e, "reason", None), FileNotFoundError):
            return "not_found", None
        return "error", None
    except Exception:  # noqa: BLE001  网络不可达/超时/TLS 等一律视为未知，不中断构建
        return "error", None


def sz_prev_urls(kind):
    """上一版已发布内容的 URL 列表（SZ_PREV_CSV_URL / SZ_PREV_META_URL 可覆写，
    供本地 file:// 模拟）。"""
    env = os.environ.get("SZ_PREV_%s_URL" % kind)
    if env:
        return [env]
    return SZ_PREV_CSV_URLS if kind == "CSV" else SZ_PREV_META_URLS


def sz_fetch_prev():
    """取上一版已发布 sz_index_daily.csv。返回 (bytes|None, status)。

    status ∈ ok（取到且通过日线校验）/ not_found（快照仓库无此文件，如首次运行）/
    invalid（取到但内容不通过校验）/ unknown（各 URL 均不可达）。
    """
    saw_not_found = saw_invalid = False
    for u in sz_prev_urls("CSV"):
        st, b = _sz_fetch_url(u)
        if st == "not_found":
            saw_not_found = True
        elif st == "ok" and b:
            if not fsz.validate_csv_bytes(b):
                return b, "ok"
            saw_invalid = True
    if saw_invalid:
        return None, "invalid"
    return None, "not_found" if saw_not_found else "unknown"


def sz_fetch_prev_meta():
    """取上一版已发布 sz_meta.json（仅用于 fetched_at 沿用）。失败返回 None。"""
    for u in sz_prev_urls("META"):
        st, b = _sz_fetch_url(u)
        if st == "ok" and b:
            try:
                m = json.loads(b.decode("utf-8"))
                if isinstance(m, dict):
                    return m
            except Exception:  # noqa: BLE001
                pass
    return None


def sz_rows_of(csv_bytes):
    """已通过校验的日线 CSV → [(date, close)]（升序）。"""
    lines = csv_bytes.decode("utf-8").rstrip("\n").split("\n")
    return [tuple(l.split(",")) for l in lines[1:]]


def sz_append_tail(base_bytes, new_rows, base_last):
    """base 逐字节原样保留 + 追加 date > base_last 的行（收盘按 4 位小数字面量化）。

    返回 (新 bytes, 追加行数, 首个新日期)。new_rows 须为升序。
    """
    text = base_bytes.decode("utf-8")
    if not text.endswith("\n"):
        text += "\n"
    added = ["%s,%s" % (d, fsz.fmt_close4(c, d)) for d, c in new_rows if d > base_last]
    out = (text + "".join(l + "\n" for l in added)).encode("utf-8")
    return out, len(added), (added[0].split(",")[0] if added else None)


def sz_tail_consistent(base_rows, em_rows, days=SZ_OVERLAP_DAYS, tol=SZ_TAIL_TOL):
    """备源与上一版在最近 N 个重叠交易日的收盘比对（差 ≤ tol 视为同一口径）。

    返回 (一致?, 比对天数, 最大差, 首个超差日期)。
    """
    base_map = dict(base_rows)
    em_map = dict(em_rows)
    base_last = base_rows[-1][0]
    common = sorted(d for d in em_map if d in base_map and d <= base_last)
    window = common[-days:] if days else common
    if not window:
        return False, 0, 0.0, None
    max_diff, worst = 0.0, None
    for d in window:
        diff = abs(float(base_map[d]) - float(em_map[d]))
        if diff > max_diff:
            max_diff, worst = diff, d
    ok = max_diff <= tol + 1e-9
    return ok, len(window), max_diff, (None if ok else worst)


def sz_now_beijing():
    """当前北京时间（UTC+8）。可替换的取时函数——sz_day_closed / 收盘闸门只经
    本函数取「现在」，测试可 monkeypatch 本函数或用环境变量
    SZ_NOW_BJ=YYYY-MM-DDTHH:MM:SS 覆写（按北京时间解释），离线复现盘中/收盘后
    两种时刻；不设即取真实当前时刻。
    """
    ov = os.environ.get("SZ_NOW_BJ")
    if ov:
        return dt.datetime.strptime(ov, "%Y-%m-%dT%H:%M:%S").replace(
            tzinfo=dt.timezone(dt.timedelta(hours=8)))
    return dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=8)


def sz_day_closed(d, now_bj=None):
    """该交易日收盘价是否已可得：过去日期恒真；当日须北京时间 ≥ 15:05。

    东方财富 push2his 在交易时段会给出以实时行情充当「收盘」的当日行——盘中值
    不是收盘价，不得发布；主源 cnindex 盘中通常不返回当日行，但同一闸门也在主源
    成功路径复用（防其行为某日变化后盘中值被当收盘发布）。Actions runner 为 UTC，
    北京时间 = UTC+8；now_bj 可传入以省去逐行取时。
    """
    if now_bj is None:
        now_bj = sz_now_beijing()
    if d != now_bj.date().isoformat():
        return True
    return now_bj.time() >= SZ_CLOSE_TIME


def sz_drop_open_day_rows(csv_bytes):
    """收盘闸门：从日线 CSV 里去掉「当日且北京时间未到 15:05」的行（只会出现在尾部）。

    返回 (新 bytes, 被去掉的日期列表)；没有行被去掉时返回 (原 bytes, [])。
    已通过校验的行是「date,close」且收盘为 4 位小数字面量，重组与原文逐字节一致，
    故被保留的前缀与原文件逐字节相同。
    """
    now_bj = sz_now_beijing()
    rows = sz_rows_of(csv_bytes)
    kept = [r for r in rows if sz_day_closed(r[0], now_bj)]
    skipped = [r[0] for r in rows if not sz_day_closed(r[0], now_bj)]
    if not skipped:
        return csv_bytes, []
    out = (fsz.HEADER + "\n" + "".join("%s,%s\n" % r for r in kept)).encode("utf-8")
    return out, skipped


def sz_make_meta(csv_bytes, ok, source, note, generated_at, prev_bytes, prev_meta):
    """组装 sz_meta.json（键序固定）。数据与上一版逐字节一致时沿用其 fetched_at，
    避免时间戳每 4 小时刷新触发无意义提交。"""
    rows = sz_rows_of(csv_bytes)
    if (prev_bytes is not None and csv_bytes == prev_bytes
            and isinstance(prev_meta, dict) and prev_meta.get("fetched_at")):
        fetched_at = prev_meta["fetched_at"]
    else:
        fetched_at = generated_at
    return {
        "schema": 1,
        "ok": bool(ok),
        "source": source,
        "fetched_at": fetched_at,
        "rows": len(rows),
        "first_date": rows[0][0],
        "last_date": rows[-1][0],
        "data_sha256": hashlib.sha256(csv_bytes).hexdigest(),
        "note": note,
    }


def sz_validate_meta(meta, csv_bytes):
    """sz_meta.json 的逐项自检（--check 报告用；csv_bytes 为 None 时跳过数据一致性）。"""
    problems = []
    if list(meta.keys()) != SZ_META_KEYS:
        problems.append("sz_meta.json 键序应为 %s，实际 %s" % (SZ_META_KEYS, list(meta.keys())))
    if not isinstance(meta.get("ok"), bool):
        problems.append("sz_meta.ok 应为布尔值，实际 %r" % (meta.get("ok"),))
    if not isinstance(meta.get("note"), str) or not meta.get("note"):
        problems.append("sz_meta.note 应为非空字符串")
    if csv_bytes is not None:
        rows = sz_rows_of(csv_bytes)
        if meta.get("rows") != len(rows):
            problems.append("sz_meta.rows=%r 与实际行数 %d 不一致" % (meta.get("rows"), len(rows)))
        if meta.get("first_date") != rows[0][0] or meta.get("last_date") != rows[-1][0]:
            problems.append("sz_meta 首末日期与 sz_index_daily.csv 不一致")
        if meta.get("data_sha256") != hashlib.sha256(csv_bytes).hexdigest():
            problems.append("sz_meta.data_sha256 与 sz_index_daily.csv 实际 sha256 不一致")
    return problems


def build_sz_section(data_dir, sz_ok, generated_at, offline=False):
    """生成快照仓的 sz_index_daily.csv 与 sz_meta.json（详见模块 docstring 的策略）。

    返回 {"csv_bytes": bytes|None, "meta": dict|None, "report": dict, "problems": list}。
    problems 仅在 --check（offline）模式下因本地基准缺失/校验失败而填充——线上
    模式的一切失败都已转化为回退策略与 ok=false 的 meta，不影响主三件套。
    """
    rep: dict = {"fetch_ok": bool(sz_ok), "offline": bool(offline)}
    raw_path = os.path.join(data_dir, SZ_RAW_NAME)
    local_bytes = None
    local_problems = []
    if os.path.exists(raw_path):
        with open(raw_path, "rb") as f:
            local_bytes = f.read()
        local_problems = fsz.validate_csv_bytes(local_bytes)
    else:
        local_problems = ["本地基准文件缺失：%s" % raw_path]

    # 上一版已发布内容与上一版 meta（离线自检时不联网）
    if offline:
        prev_bytes, prev_status, prev_meta = None, "skipped", None
    else:
        prev_bytes, prev_status = sz_fetch_prev()
        prev_meta = sz_fetch_prev_meta() if prev_status == "ok" else None
    rep["prev_status"] = prev_status

    def finish(csv_bytes, ok, source, note, problems=None):
        meta = sz_make_meta(csv_bytes, ok, source, note, generated_at, prev_bytes, prev_meta)
        rep.update({
            "source": source, "ok": bool(ok), "note": note,
            "rows": meta["rows"], "first_date": meta["first_date"],
            "last_date": meta["last_date"],
            "csv_sha256": meta["data_sha256"],
            "fetched_at": meta["fetched_at"],
            "problems": problems or [],
        })
        return {"csv_bytes": csv_bytes, "meta": meta, "report": rep, "problems": problems or []}

    # —— --check（离线）：只做本地基准的结构自检，不联网、不执行回退 ——
    if offline:
        if local_bytes is not None and not local_problems:
            return finish(local_bytes, True, SZ_SRC_MAIN,
                          "（--check 离线自检）本地基准存在且通过校验；"
                          "未联网比对上一版、未执行备源回退（回退行为由 --out-dir 模式覆盖）")
        rep["problems"] = local_problems
        return {"csv_bytes": None, "meta": None, "report": rep, "problems": local_problems}

    # —— 主路径：取数成功且本地基准通过校验 → 全量覆盖 ——
    primary_truncated = None
    if sz_ok and local_bytes is not None and not local_problems:
        # 收盘闸门（与备源同一套，sz_day_closed）：北京时间 15:05 前的当日行不发布
        # ——主源 cnindex 盘中通常不返回当日行，此为兜底（防其行为某日变化后盘中值
        # 被当收盘发布）。被跳过的日期写入 report（main_skipped_intraday）与 note。
        gated_local, skipped_main = sz_drop_open_day_rows(local_bytes)
        if skipped_main:
            rep["main_skipped_intraday"] = skipped_main
        prev_last = fsz.last_date_of(prev_bytes) if prev_status == "ok" and prev_bytes else None
        local_last = fsz.last_date_of(gated_local)
        if prev_last is None or local_last >= prev_last:
            # 防截断护栏（独审建议 2）：上一版已发布文件可得且主源结果行数少于上一版
            # → 主源结果疑似中段截断（末日不早于上一版、行数反而更少），弃用本次
            # 主源结果，按主源失败走下方备源/沿用逻辑；原因写入 note 与 report。
            local_rows_n = len(sz_rows_of(gated_local))
            prev_rows_n = len(sz_rows_of(prev_bytes)) if prev_bytes is not None else None
            if prev_rows_n is not None and local_rows_n < prev_rows_n:
                primary_truncated = ("主源结果疑似截断：行数 %d 少于上一版已发布文件行数 %d"
                                     "（主源末日 %s 不早于上一版末日 %s，行数反而更少）"
                                     % (local_rows_n, prev_rows_n, local_last, prev_last))
                rep["primary_truncated"] = {"local_rows": local_rows_n,
                                            "prev_rows": prev_rows_n}
            else:
                note = ("主源国证指数（399001 编制机构深圳证券信息有限公司官方接口）"
                        "全历史取回并经 fetch_sz_index.py 校验（表头/日期严格递增/收盘为"
                        "官方 4 位小数字面量/首日 1991-04-03/行数 ≥ 8000/无回退/行数"
                        "不少于已有文件），全量覆盖。")
                if skipped_main:
                    note += ("当日行 %s 在北京时间 15:05 收盘前，不发布（盘中值不是"
                             "收盘价）。" % "、".join(skipped_main))
                return finish(gated_local, True, SZ_SRC_MAIN, note)
        else:
            # 主源成功但数据截至日落后于已发布版（上一版含此前备源追加的尾部）：
            # 保留已发布前缀，仅追加主源在其后的官方交易日，防止发布内容回退。
            csvb, n, first_new = sz_append_tail(prev_bytes, sz_rows_of(gated_local), prev_last)
            if n == 0:
                note = ("主源成功但数据截至 %s 落后于已发布版（%s，含此前备源尾部追加），"
                        "且无其后新交易日：沿用已发布内容。" % (local_last, prev_last))
                if skipped_main:
                    note += ("当日行 %s 在北京时间 15:05 收盘前，不追加（盘中值不是"
                             "收盘价）。" % "、".join(skipped_main))
                return finish(prev_bytes, True, SZ_SRC_MAIN_LAG, note)
            return finish(csvb, True, SZ_SRC_MAIN_LAG,
                          "主源成功但数据截至 %s 落后于已发布版（%s，含此前备源尾部追加）："
                          "保留已发布内容，仅追加其后 %d 个官方交易日（%s 起）。"
                          % (local_last, prev_last, n, first_new))

    # —— 主源失败（或本地基准不可用 / 主源结果疑似截断）→ 备源「只追加尾部」 ——
    main_reason = []
    if not sz_ok:
        main_reason.append("主源取数步骤失败（SZ_FETCH_OK=0；原因见取数脚本 stderr 与工作流日志）")
    if primary_truncated:
        main_reason.append(primary_truncated)
    if local_bytes is None:
        main_reason.append("本地基准文件缺失：%s" % raw_path)
    elif local_problems:
        main_reason.append("本地基准校验未通过：" + "；".join(local_problems[:3]))
    rep["main_fail_reason"] = main_reason

    base_bytes = base_desc = None
    if prev_status == "ok":
        base_bytes, base_desc = prev_bytes, "上一版已发布内容（截至 %s）" % fsz.last_date_of(prev_bytes)
    elif prev_status == "not_found" and local_bytes is not None and not local_problems:
        base_bytes, base_desc = local_bytes, "仓库内置基准（快照仓库此前无指数文件）"
    # prev 为 unknown/invalid 时不以本地文件为底——无法确认已发布状态，宁可不更新防回退。

    em_err = None
    em_rows = None
    if base_bytes is not None:
        try:
            em_rows, _raw = fsz.fetch_eastmoney_rows()
        except Exception as e:  # noqa: BLE001
            em_err = "备源东方财富取数失败：%s" % e
        rep["em_fetch_ok"] = em_rows is not None
        if em_rows is not None:
            ok, checked, max_diff, worst = sz_tail_consistent(sz_rows_of(base_bytes), em_rows)
            rep["em_overlap"] = {"days": checked, "max_diff": round(max_diff, 4)}
            if not ok:
                em_err = ("备源口径不一致：最近 %d 个重叠交易日中 %s 收盘差 %.4f（> %.2f），"
                          "拒绝以备源更新" % (checked, worst, max_diff, SZ_TAIL_TOL))
            else:
                base_last = fsz.last_date_of(base_bytes)
                new_rows = [r for r in em_rows if r[0] > base_last and sz_day_closed(r[0])]
                skipped = [r[0] for r in em_rows if r[0] > base_last and not sz_day_closed(r[0])]
                if skipped:
                    rep["em_skipped_intraday"] = skipped
                csvb, n, first_new = sz_append_tail(base_bytes, new_rows, base_last)
                common = "与%s最近 %d 个重叠交易日最大差 %.4f（≤ %.2f，视为同一口径）" % (
                    base_desc, checked, max_diff, SZ_TAIL_TOL)
                if n == 0:
                    return finish(csvb, True, SZ_SRC_EM,
                                  "主源失败（%s）；备源东方财富%s，无已收盘的新交易日，"
                                  "文件内容与%s逐字节一致。"
                                  % ("；".join(main_reason), common, base_desc))
                return finish(csvb, True, SZ_SRC_EM,
                              "主源失败（%s）；以东方财富备源在%s之后追加 %d 个交易日"
                              "（%s 起，当日行仅收盘后追加）；%s；备源收盘为 2 位小数，"
                              "按文件 4 位小数格式补零，数值不变。"
                              % ("；".join(main_reason), base_desc, n, first_new, common))

    # —— 都失败 → 沿用上一版（如实标记未取到新数据） ——
    if prev_status == "ok":
        return finish(prev_bytes, False, SZ_SRC_PREV,
                      "主源失败（%s）；备源亦不可用（%s）——沿用上一版已发布内容"
                      "（截至 %s），本次未取到新数据。"
                      % ("；".join(main_reason), em_err or "未尝试", fsz.last_date_of(prev_bytes)))
    if (prev_status == "not_found" and local_bytes is not None and not local_problems):
        return finish(local_bytes, False, SZ_SRC_BUILTIN,
                      "主源失败（%s）；备源亦不可用（%s）；快照仓库尚无指数文件"
                      "（prev=%s），沿用仓库内置基准（国证指数官方数据，截至 %s）。"
                      % ("；".join(main_reason), em_err or "未尝试", prev_status,
                         fsz.last_date_of(local_bytes)))
    # 盲态（prev=unknown/invalid，或本地基准亦不可用）：无法确认上一版已发布内容，
    # 不产出 sz_index_daily.csv，只发布 ok=false 的状态——快照仓库既有数据文件
    # 保持不变，宁可少更新一次也不冒回退风险；fetched_at 置 null 以免时间戳漂移
    # 造成无意义提交。
    meta = {"schema": 1, "ok": False, "source": SZ_SRC_PREV, "fetched_at": None,
            "rows": None, "first_date": None, "last_date": None,
            "data_sha256": None,
            "note": "主源失败（%s）；备源亦不可用（%s）；且无法确认上一版已发布内容"
                    "（prev=%s）——为防数据回退，本次不产出 sz_index_daily.csv，"
                    "快照仓库既有文件保持不变。" % ("；".join(main_reason), em_err or "未尝试", prev_status)}
    rep.update({"source": meta["source"], "ok": False, "note": meta["note"],
                "rows": None, "first_date": None, "last_date": None,
                "csv_sha256": None, "fetched_at": None, "problems": []})
    return {"csv_bytes": None, "meta": meta, "report": rep, "problems": []}


def main() -> int:
    ap = argparse.ArgumentParser(
        description="生成公共数据快照仓库的文件（data.csv/meta.json/README.md"
                    " + sz_index_daily.csv/sz_meta.json）")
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
    # 指数两件套的说明为「在现有文字后追加」，既有句子与占位符一字不改（§11 S1）
    readme = README_TMPL.format(last_month=meta["last_month"]) + README_SZ_APPEND

    # 深证成指两件套：独立生成，任何异常都降级为 ok=false 的 meta，不影响主三件套
    try:
        sz = build_sz_section(args.data_dir, env_flag("SZ_FETCH_OK"),
                              generated_at, offline=args.check)
    except Exception as e:  # noqa: BLE001  兜底：指数链路自身 bug 也不阻断四曲线发布
        sz = {"csv_bytes": None,
              "meta": {"schema": 1, "ok": False, "source": SZ_SRC_PREV,
                       "fetched_at": None, "rows": None, "first_date": None,
                       "last_date": None, "data_sha256": None,
                       "note": "指数两件套生成异常：%r" % (e,)},
              "report": {"ok": False, "note": "指数两件套生成异常：%r" % (e,)},
              "problems": []}
    sz_problems = sz_validate_meta(sz["meta"], sz["csv_bytes"]) if sz["meta"] else []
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
        "sz_index": sz["report"],
        "sz_problems": sz_problems,
    }

    if args.check:
        report["mode"] = "check"
        report["PASS"] = not problems and not sz_problems and not sz["problems"]
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 0 if report["PASS"] else 1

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
    if sz["csv_bytes"] is not None:
        out_sz_data = os.path.join(args.out_dir, SZ_SNAP_NAME)
        with open(out_sz_data, "wb") as f:
            f.write(sz["csv_bytes"])
    if sz["meta"] is not None:
        out_sz_meta = os.path.join(args.out_dir, SZ_META_NAME)
        sz_meta_bytes = (json.dumps(sz["meta"], ensure_ascii=False, indent=2)
                         + "\n").encode("utf-8")
        with open(out_sz_meta, "wb") as f:
            f.write(sz_meta_bytes)
    report["mode"] = "build"
    report["out"] = {
        "data.csv": {"bytes": len(csv_bytes), "sha256": meta["data_sha256"]},
        "meta.json": {"bytes": len(meta_bytes)},
        "README.md": {"bytes": len(readme.encode("utf-8"))},
    }
    if sz["csv_bytes"] is not None:
        report["out"][SZ_SNAP_NAME] = {
            "bytes": len(sz["csv_bytes"]),
            "sha256": sz["meta"]["data_sha256"] if sz["meta"] else
            hashlib.sha256(sz["csv_bytes"]).hexdigest(),
        }
    if sz["meta"] is not None:
        report["out"][SZ_META_NAME] = {"ok": sz["meta"]["ok"]}
    report["PASS"] = True
    print(json.dumps(report, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
